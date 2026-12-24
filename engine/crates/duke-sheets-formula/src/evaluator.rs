//! Formula evaluator
//!
//! Evaluates formula ASTs to produce values.

use crate::array::{combine, from_stored, Grid, SparseArray, View};
use crate::ast::{
    BinaryOperator, CellReference, ExternalReference, FormulaExpr, RangeReference,
    StructuredRefSpecifier, StructuredReference, UnaryOperator,
};
use crate::error::{FormulaError, FormulaResult};
use crate::functions::criteria::Pattern;
use crate::functions::logical::{eval_ifs_condition, switch_values_match};
use crate::functions::lookup::to_i64_trunc;
use crate::lambda::{self, Lambda, Scope};
use crate::search::{find, find_in_reference, Mode};
use crate::{reference, shape, sheets};
use duke_sheets_core::{CellError, CellRange, CellValue, ExternalBook, Table, Workbook};
use std::sync::Arc;

/// Ranges up to this many cells are read whole.
const READ_WHOLE: usize = 1024;

/// Value types during formula evaluation
#[derive(Debug, Clone, PartialEq)]
pub enum FormulaValue {
    Number(f64),
    String(String),
    Boolean(bool),
    Error(CellError),
    Array {
        data: Grid,
        /// The reference this array was read from. `None` for computed arrays.
        source: Option<Box<RangeSource>>,
    },
    /// An array with a repeated tail, such as a whole column. Functions only receive
    /// one if [`crate::shape`] says they handle it.
    Sparse(Box<SparseArray>),
    /// A function value made by LAMBDA.
    Lambda(Arc<Lambda>),
    Empty,
}

/// Identifies the worksheet range an array was materialized from.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct RangeSource {
    pub sheet: usize,
    pub start_row: u32,
    pub start_col: u16,
    pub end_row: u32,
    pub end_col: u16,
}

impl RangeSource {
    pub fn rows(&self) -> usize {
        (self.end_row - self.start_row) as usize + 1
    }

    pub fn cols(&self) -> usize {
        usize::from(self.end_col - self.start_col) + 1
    }
}

impl FormulaValue {
    /// Convert to number, if possible
    pub fn as_number(&self) -> Option<f64> {
        match self {
            FormulaValue::Number(n) => Some(*n),
            FormulaValue::Boolean(true) => Some(1.0),
            FormulaValue::Boolean(false) => Some(0.0),
            FormulaValue::String(s) => crate::coerce::number_from_text(s),
            FormulaValue::Empty => Some(0.0),
            _ => None,
        }
    }

    /// Force conversion to number for arithmetic
    pub fn to_number(&self) -> FormulaResult<f64> {
        self.as_number()
            .ok_or_else(|| FormulaError::Evaluation(format!("Cannot convert {:?} to number", self)))
    }

    /// Convert to boolean
    pub fn as_bool(&self) -> Option<bool> {
        match self {
            FormulaValue::Boolean(b) => Some(*b),
            FormulaValue::Number(n) => Some(*n != 0.0),
            FormulaValue::String(s) => {
                let upper = s.to_uppercase();
                if upper == "TRUE" {
                    Some(true)
                } else if upper == "FALSE" {
                    Some(false)
                } else {
                    None
                }
            }
            _ => None,
        }
    }

    /// Convert to string
    pub fn as_string(&self) -> String {
        match self {
            FormulaValue::Number(n) => {
                // Format like Excel: no trailing zeros, but reasonable precision
                if n.fract() == 0.0 && n.abs() < 1e15 {
                    format!("{}", *n as i64)
                } else {
                    format!("{}", n)
                }
            }
            FormulaValue::String(s) => s.clone(),
            FormulaValue::Boolean(true) => "TRUE".to_string(),
            FormulaValue::Boolean(false) => "FALSE".to_string(),
            FormulaValue::Error(e) => e.to_string(),
            FormulaValue::Empty => String::new(),
            FormulaValue::Array { .. } | FormulaValue::Sparse(_) => "#VALUE!".to_string(),
            FormulaValue::Lambda(_) => "#CALC!".to_string(),
        }
    }

    /// Check if this is an error
    pub fn is_error(&self) -> bool {
        matches!(self, FormulaValue::Error(_))
    }

    /// The reference this value was read from, if it is a range.
    pub fn source(&self) -> Option<&RangeSource> {
        match self {
            FormulaValue::Array { source, .. } => source.as_deref(),
            FormulaValue::Sparse(array) => array.source.as_deref(),
            _ => None,
        }
    }

    /// Get the error if this is one
    pub fn get_error(&self) -> Option<CellError> {
        match self {
            FormulaValue::Error(e) => Some(*e),
            _ => None,
        }
    }
}

impl From<CellValue> for FormulaValue {
    fn from(value: CellValue) -> Self {
        match value {
            CellValue::Empty => FormulaValue::Empty,
            CellValue::Number(n) => FormulaValue::Number(n),
            CellValue::String(s) => FormulaValue::String(s.as_str().to_string()),
            CellValue::Boolean(b) => FormulaValue::Boolean(b),
            CellValue::Error(e) => FormulaValue::Error(e),
            // SpillTarget values should be resolved by looking up the source cell
            // In this simple conversion, we return Empty - proper resolution
            // happens in the worksheet's get_value methods
            CellValue::SpillTarget { .. } => FormulaValue::Empty,
            CellValue::RichText(runs) => {
                FormulaValue::String(duke_sheets_core::rich_text_to_plain(&runs))
            }
        }
    }
}

impl From<&CellValue> for FormulaValue {
    fn from(value: &CellValue) -> Self {
        match value {
            CellValue::Empty => FormulaValue::Empty,
            CellValue::Number(n) => FormulaValue::Number(*n),
            CellValue::String(s) => FormulaValue::String(s.as_str().to_string()),
            CellValue::Boolean(b) => FormulaValue::Boolean(*b),
            CellValue::Error(e) => FormulaValue::Error(*e),
            CellValue::SpillTarget { .. } => FormulaValue::Empty,
            CellValue::RichText(runs) => {
                FormulaValue::String(duke_sheets_core::rich_text_to_plain(runs))
            }
        }
    }
}

impl From<FormulaValue> for CellValue {
    fn from(value: FormulaValue) -> Self {
        match value {
            FormulaValue::Empty => CellValue::Empty,
            FormulaValue::Number(n) => CellValue::Number(n),
            FormulaValue::String(s) => CellValue::String(s.into()),
            FormulaValue::Boolean(b) => CellValue::Boolean(b),
            FormulaValue::Error(e) => CellValue::Error(e),
            FormulaValue::Array { .. } | FormulaValue::Sparse(_) => {
                CellValue::Error(CellError::Value)
            }
            FormulaValue::Lambda(_) => CellValue::Error(CellError::Calc),
        }
    }
}

// Re-export ImageInfo/ImageSizing from core so existing imports keep working.
pub use duke_sheets_core::{ImageInfo, ImageSizing};

/// Context for formula evaluation
#[allow(clippy::type_complexity)]
#[derive(Clone, Copy)]
pub struct EvaluationContext<'a> {
    /// Reference to the workbook for cell lookups
    pub workbook: Option<&'a Workbook>,
    /// Current worksheet index
    pub current_sheet: usize,
    /// Current cell row (for relative references)
    pub current_row: u32,
    /// Current cell column (for relative references)
    pub current_col: u16,
    /// Optional WEBSERVICE callback.
    pub web_service_fn: Option<&'a (dyn Fn(&str) -> Option<String> + Send + Sync)>,
    /// Optional RTD callback.
    pub rtd_fn: Option<&'a (dyn Fn(&str, &str, &[String]) -> Option<String> + Send + Sync)>,
    /// Optional external add-in function callback for `[N]!Name(args)` calls.
    pub external_fn:
        Option<&'a (dyn Fn(&str, &str, &[String]) -> Option<FormulaValue> + Send + Sync)>,
    /// Optional IMAGE metadata sink.
    pub image_sink: Option<&'a (dyn Fn(usize, u32, u16, ImageInfo) + Send + Sync)>,
    /// Shared evaluation cache (range materialization, lookup indexes, sheet names).
    pub eval_cache: Option<&'a crate::eval_cache::EvalCache>,
    /// Names given by LET and LAMBDA.
    pub(crate) scope: Option<&'a Scope<'a>>,
    /// How many named formulas and LAMBDA calls surround this one.
    pub(crate) depth: u32,
}

impl<'a> EvaluationContext<'a> {
    /// Create a new evaluation context
    pub fn new(workbook: Option<&'a Workbook>, sheet: usize, row: u32, col: u16) -> Self {
        Self {
            workbook,
            current_sheet: sheet,
            current_row: row,
            current_col: col,
            web_service_fn: None,
            rtd_fn: None,
            external_fn: None,
            image_sink: None,
            eval_cache: None,
            scope: None,
            depth: 0,
        }
    }

    /// Create a simple context without workbook (for testing)
    pub fn simple() -> Self {
        Self::new(None, 0, 0, 0)
    }

    /// Resolve sheet name to index, using eval_cache (Tier 3) when available.
    fn resolve_sheet_index(
        &self,
        sheet: Option<&str>,
        workbook: &Workbook,
    ) -> Result<usize, FormulaValue> {
        match sheet {
            Some(name) => {
                if let Some(cache) = self.eval_cache {
                    if let Some(&idx) = cache.sheet_names.get(name) {
                        return Ok(idx);
                    }
                    // Fall back to case-insensitive
                    if let Some((_, &idx)) = cache
                        .sheet_names
                        .iter()
                        .find(|(k, _)| k.eq_ignore_ascii_case(name))
                    {
                        return Ok(idx);
                    }
                    Err(FormulaValue::Error(CellError::Ref))
                } else {
                    workbook
                        .sheet_index(name)
                        .ok_or(FormulaValue::Error(CellError::Ref))
                }
            }
            None => Ok(self.current_sheet),
        }
    }

    /// Get a cell value from the workbook
    pub fn get_cell_value(&self, sheet: Option<&str>, row: u32, col: u16) -> FormulaValue {
        let workbook = match self.workbook {
            Some(wb) => wb,
            None => return FormulaValue::Empty,
        };

        let sheet_idx = match self.resolve_sheet_index(sheet, workbook) {
            Ok(idx) => idx,
            Err(e) => return e,
        };

        let worksheet = match workbook.worksheet(sheet_idx) {
            Some(ws) => ws,
            None => return FormulaValue::Error(CellError::Ref),
        };

        worksheet.get_value_at_ref(row, col).into()
    }

    /// Sheet index for a sheet name, or the current sheet.
    pub(crate) fn sheet_index(&self, name: Option<&str>) -> Option<usize> {
        self.resolve_sheet_index(name, self.workbook?).ok()
    }

    /// Get a range of cell values as an array.
    pub fn get_range_values(
        &self,
        sheet: Option<&str>,
        start_row: u32,
        start_col: u16,
        end_row: u32,
        end_col: u16,
    ) -> FormulaValue {
        let Some(workbook) = self.workbook else {
            return FormulaValue::Array {
                data: Grid::default(),
                source: None,
            };
        };
        match self.resolve_sheet_index(sheet, workbook) {
            Ok(sheet) => self.read_range(RangeSource {
                sheet,
                start_row,
                start_col,
                end_row,
                end_col,
            }),
            Err(error) => error,
        }
    }

    /// Read a referenced range. A calculation reads each range once and shares it.
    ///
    /// Large ranges stop one row and column after the last value on the sheet, and
    /// come back as [`FormulaValue::Sparse`] when that leaves anything out.
    pub(crate) fn read_range(&self, source: RangeSource) -> FormulaValue {
        let (rows, cols) = (source.rows(), source.cols());
        let value = |data: Grid, source: RangeSource| {
            let source = Some(Box::new(source));
            if data.len() == rows && data.width() == cols {
                FormulaValue::Array { data, source }
            } else {
                FormulaValue::Sparse(Box::new(SparseArray {
                    data,
                    rows,
                    cols,
                    source,
                }))
            }
        };
        if let Some(data) = self.eval_cache.and_then(|cache| cache.ranges.get(&source)) {
            return value(data.clone(), source);
        }
        let Some(worksheet) = self
            .workbook
            .and_then(|workbook| workbook.worksheet(source.sheet))
        else {
            return FormulaValue::Error(CellError::Ref);
        };
        let (stored_rows, stored_cols) = if rows * cols <= READ_WHOLE {
            (rows, cols)
        } else {
            let (used_rows, used_cols) = worksheet.value_extent();
            (
                rows.min(used_rows.saturating_sub(source.start_row) as usize + 1),
                cols.min(usize::from(used_cols.saturating_sub(source.start_col)) + 1),
            )
        };
        let data: Vec<Vec<FormulaValue>> = (0..stored_rows as u32)
            .map(|row| {
                (0..stored_cols as u16)
                    .map(|col| {
                        worksheet
                            .get_value_at_ref(source.start_row + row, source.start_col + col)
                            .into()
                    })
                    .collect()
            })
            .collect();
        let data = Grid::from(data);
        if let Some(cache) = self.eval_cache {
            cache.ranges.insert(source.clone(), data.clone());
        }
        value(data, source)
    }

    /// Read a reference: one cell as a plain value, more as an array.
    pub(crate) fn read(&self, source: RangeSource) -> FormulaValue {
        if source.rows() > 1 || source.cols() > 1 {
            return self.read_range(source);
        }
        match self
            .workbook
            .and_then(|workbook| workbook.worksheet(source.sheet))
        {
            Some(worksheet) => worksheet
                .get_value_at_ref(source.start_row, source.start_col)
                .into(),
            None => FormulaValue::Error(CellError::Ref),
        }
    }

    /// The remembered value of cells in a linked workbook. Formulas give its number, or
    /// its file name when a person typed them.
    fn read_external(&self, reference: &ExternalReference) -> FormulaValue {
        let find = || {
            let book = self.external_book(&reference.book)?;
            let sheet = match &reference.sheet {
                Some(name) => book.sheet(name)?,
                None => book.sheets.first()?,
            };
            // Nothing remembered means that the workbook was never read.
            (!sheet.cells.is_empty()).then_some(sheet)
        };
        let Some(sheet) = find() else {
            return FormulaValue::Error(CellError::Ref);
        };
        let cell = |row: u32, col: u16| {
            sheet
                .cells
                .get(&(row, col))
                .map_or(FormulaValue::Empty, FormulaValue::from)
        };
        let area = &reference.area;
        let (rows, cols) = (area.row_count() as usize, area.col_count() as usize);
        if rows == 1 && cols == 1 {
            return cell(area.start.row, area.start.col);
        }
        // One blank row and column after the last ones stand for the rest.
        let stored = sheet.stored(area);
        let (last_row, last_col) = (
            (stored.end.row + 1).min(area.end.row),
            (stored.end.col + 1).min(area.end.col),
        );
        let data: Vec<Vec<FormulaValue>> = (area.start.row..=last_row)
            .map(|row| {
                (area.start.col..=last_col)
                    .map(|col| cell(row, col))
                    .collect()
            })
            .collect();
        let data = Grid::from(data);
        if data.len() == rows && data.width() == cols {
            FormulaValue::Array { data, source: None }
        } else {
            FormulaValue::Sparse(Box::new(SparseArray {
                data,
                rows,
                cols,
                source: None,
            }))
        }
    }

    fn external_book(&self, book: &str) -> Option<&'a ExternalBook> {
        let books = self.workbook?.external_books();
        match book.parse::<usize>() {
            Ok(number) => books.get(number.checked_sub(1)?),
            Err(_) => books.iter().find(|known| {
                let file = known.target.rsplit(['/', '\\']).next().unwrap_or_default();
                file.replace("%20", " ").eq_ignore_ascii_case(book)
            }),
        }
    }

    /// A name defined in a linked workbook: `[1]!Rate`. `[0]` is this workbook.
    fn external_name(&self, name: &str) -> Option<FormulaResult<FormulaExpr>> {
        let (book, name) = name.strip_prefix('[')?.split_once(']')?;
        let name = name.trim_start_matches('!');
        if book == "0" {
            return self.named_formula(name);
        }
        let names = &self.external_book(book)?.names;
        let (_, refers_to) = names
            .iter()
            .find(|(known, _)| known.eq_ignore_ascii_case(name))?;
        let text = refers_to.trim_start_matches('=');
        Some(
            crate::parser::parse_formula(&format!("={text}")).map(|formula| match formula {
                FormulaExpr::CellRef(CellReference { sheet, address }) => {
                    let area = CellRange::new(address, address);
                    FormulaExpr::ExternalRef(ExternalReference {
                        book: book.to_string(),
                        sheet,
                        area,
                    })
                }
                FormulaExpr::RangeRef(RangeReference { sheet, range }) => {
                    FormulaExpr::ExternalRef(ExternalReference {
                        book: book.to_string(),
                        sheet,
                        area: range,
                    })
                }
                other => other,
            }),
        )
    }

    /// The formula a defined name stands for, or `None` if there is no such name.
    pub fn named_formula(&self, name: &str) -> Option<FormulaResult<FormulaExpr>> {
        if name.starts_with('[') {
            return self.external_name(name);
        }
        // `Sheet1!Rate` is the name as Sheet1 sees it.
        let (sheet, name) = match name.rsplit_once('!') {
            Some((sheet, name)) => (self.sheet_index(Some(sheet))?, name),
            None => (self.current_sheet, name),
        };
        let named = self.workbook?.get_named_range(name, sheet)?;
        let text = named.refers_to.trim_start_matches('=');
        Some(crate::parser::parse_formula(&format!("={text}")))
    }

    /// Resolve a defined name to its value.
    pub fn resolve_named_range(&self, name: &str) -> Result<FormulaValue, FormulaError> {
        let Some(formula) = self.named_formula(name) else {
            return Ok(FormulaValue::Error(CellError::Name));
        };
        match self.without_locals().deeper() {
            Some(inner) => evaluate(&formula?, &inner),
            None => Ok(FormulaValue::Error(CellError::Num)),
        }
    }

    /// The cells of a structured reference such as `Table1[Revenue]`, `Table1[@Col]`
    /// or `Table1[[#Headers],[Col]]`.
    pub(crate) fn structured_reference(
        &self,
        reference: &StructuredReference,
    ) -> FormulaResult<Result<RangeSource, CellError>> {
        use StructuredRefSpecifier::{All, Data, Headers, ThisRow, Totals};

        let workbook = self.workbook.ok_or_else(|| {
            FormulaError::InvalidReference(
                "No workbook context for structured reference".to_string(),
            )
        })?;
        // An unqualified reference such as [Column] means the table around this cell.
        let (table, sheet) = self.find_table(workbook, reference)?;
        let area = &table.reference;
        let (start_col, end_col) = reference.columns(table).ok_or_else(|| {
            FormulaError::InvalidReference(format!(
                "Column not found in table '{}'",
                table.display_name
            ))
        })?;

        let has = |specifier| reference.specifiers.contains(&specifier);
        let data_start = area.start.row + table.header_row_count;
        let data_end = area.end.row.saturating_sub(table.totals_row_count);
        let headers = has(Headers) || has(All);
        let totals = has(Totals) || has(All);
        let data = has(Data) || has(All) || reference.specifiers.is_empty();
        let (start_row, end_row) = if has(ThisRow) {
            if reference.column.is_none() {
                return Err(FormulaError::InvalidReference(
                    "#This Row requires a column specifier".to_string(),
                ));
            }
            if !(data_start..=data_end).contains(&self.current_row) {
                return Ok(Err(CellError::Value));
            }
            (self.current_row, self.current_row)
        } else if (headers && !data && table.header_row_count == 0)
            || (totals && !data && table.totals_row_count == 0)
        {
            return Ok(Err(CellError::Ref));
        } else {
            match (headers, data, totals) {
                (true, true, true) => (area.start.row, area.end.row),
                (true, true, false) => (area.start.row, data_end),
                (false, true, true) => (data_start, area.end.row),
                (false, true, false) => (data_start, data_end),
                (true, false, false) => (area.start.row, data_start - 1),
                (false, false, true) => (data_end + 1, area.end.row),
                _ => return Ok(Err(CellError::Ref)),
            }
        };
        if start_row > end_row {
            return Ok(Err(CellError::Ref));
        }
        Ok(Ok(RangeSource {
            sheet,
            start_row,
            start_col,
            end_row,
            end_col,
        }))
    }

    /// The cells of a structured reference as an ordinary one.
    pub fn structured_cells(&self, reference: &StructuredReference) -> Option<FormulaExpr> {
        let cells = self.structured_reference(reference).ok()?.ok()?;
        Some(FormulaExpr::RangeRef(RangeReference {
            sheet: Some(self.workbook?.worksheet(cells.sheet)?.name().to_string()),
            range: CellRange::from_indices(
                cells.start_row,
                cells.start_col,
                cells.end_row,
                cells.end_col,
            ),
        }))
    }

    /// Resolve a structured table reference to a formula value.
    pub fn resolve_structured_ref(
        &self,
        reference: &StructuredReference,
    ) -> FormulaResult<FormulaValue> {
        Ok(match self.structured_reference(reference)? {
            Ok(source) => self.read(source),
            Err(error) => FormulaValue::Error(error),
        })
    }

    /// Find a table by name across all worksheets.
    ///
    /// If the structured reference has no table name (unqualified ref),
    /// searches the current worksheet for a table containing the current cell.
    fn find_table<'b>(
        &self,
        workbook: &'b Workbook,
        sr: &StructuredReference,
    ) -> FormulaResult<(&'b Table, usize)> {
        match &sr.table {
            Some(table_name) => {
                // Search all worksheets for the named table.
                for idx in 0..workbook.sheet_count() {
                    if let Some(ws) = workbook.worksheet(idx) {
                        if let Some(t) = ws.table_by_name(table_name) {
                            return Ok((t, idx));
                        }
                    }
                }
                Err(FormulaError::InvalidReference(format!(
                    "Table '{}' not found",
                    table_name
                )))
            }
            None => {
                // Unqualified ref: find a table on the current sheet
                // that contains the current cell.
                let ws = workbook.worksheet(self.current_sheet).ok_or_else(|| {
                    FormulaError::InvalidReference("Current worksheet not found".to_string())
                })?;
                for t in ws.tables() {
                    let r = &t.reference;
                    if self.current_row >= r.start.row
                        && self.current_row <= r.end.row
                        && self.current_col >= r.start.col
                        && self.current_col <= r.end.col
                    {
                        return Ok((t, self.current_sheet));
                    }
                }
                Err(FormulaError::InvalidReference(
                    "No table found containing current cell".to_string(),
                ))
            }
        }
    }
}

/// Evaluate a formula expression
pub fn evaluate(expr: &FormulaExpr, ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    match expr {
        FormulaExpr::Number(n) => Ok(FormulaValue::Number(*n)),
        FormulaExpr::String(s) => Ok(FormulaValue::String(s.clone())),
        FormulaExpr::Boolean(b) => Ok(FormulaValue::Boolean(*b)),
        FormulaExpr::Error(e) => Ok(FormulaValue::Error(*e)),
        FormulaExpr::Empty => Ok(FormulaValue::Empty),

        FormulaExpr::CellRef(cell_ref) => Ok(ctx.get_cell_value(
            cell_ref.sheet.as_deref(),
            cell_ref.address.row,
            cell_ref.address.col,
        )),

        FormulaExpr::RangeRef(range_ref) => Ok(ctx.get_range_values(
            range_ref.sheet.as_deref(),
            range_ref.range.start.row,
            range_ref.range.start.col,
            range_ref.range.end.row,
            range_ref.range.end.col,
        )),

        FormulaExpr::NameRef(name) => match ctx.local(name) {
            Some(value) => Ok(value.clone()),
            None => match ctx.resolve_named_range(name)? {
                // A built-in passed as a function: BYROW(A1:C9, SUM).
                FormulaValue::Error(CellError::Name)
                    if crate::functions::registry().get(name).is_some() =>
                {
                    Ok(FormulaValue::Lambda(Arc::new(Lambda::built_in(name))))
                }
                value => Ok(value),
            },
        },

        // Structured table references (e.g., Table1[Revenue], Table1[@Col]).
        FormulaExpr::StructuredRef(sr) => ctx.resolve_structured_ref(sr),

        FormulaExpr::ExternalRef(reference) => Ok(ctx.read_external(reference)),

        FormulaExpr::BinaryOp {
            op: BinaryOperator::Range | BinaryOperator::Intersect,
            ..
        } => Ok(match reference::resolve(expr, ctx) {
            Some(Ok(source)) => ctx.read(source),
            Some(Err(error)) => FormulaValue::Error(error),
            None => FormulaValue::Error(CellError::Value),
        }),

        FormulaExpr::BinaryOp { op, left, right } => evaluate_binary_op(*op, left, right, ctx),

        FormulaExpr::UnaryOp { op, operand } => evaluate_unary_op(*op, operand, ctx),

        FormulaExpr::Function { name, args } => evaluate_function(name, args, ctx),

        FormulaExpr::Call { callee, args } => {
            let callee = evaluate(callee, ctx)?;
            call_value(&callee, args, ctx)
        }

        FormulaExpr::ExternalFunction { book, name, args } => {
            evaluate_external_function(book, name, args, ctx)
        }

        FormulaExpr::Array(rows) => {
            let mut result_rows = Vec::new();
            for row in rows {
                let mut result_row = Vec::new();
                for expr in row {
                    result_row.push(evaluate(expr, ctx)?);
                }
                result_rows.push(result_row);
            }
            Ok(FormulaValue::Array {
                data: result_rows.into(),
                source: None,
            })
        }
    }
}

/// Call a LAMBDA with unevaluated arguments.
fn call_value(
    callee: &FormulaValue,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    match callee {
        FormulaValue::Lambda(lambda) => {
            let args = args
                .iter()
                .map(|arg| evaluate(arg, ctx))
                .collect::<Result<_, _>>()?;
            lambda.call(args, ctx)
        }
        FormulaValue::Error(error) => Ok(FormulaValue::Error(*error)),
        _ => Ok(FormulaValue::Error(CellError::Value)),
    }
}

fn is_array(value: &FormulaValue) -> bool {
    matches!(value, FormulaValue::Array { .. } | FormulaValue::Sparse(_))
}

fn apply_scalar_binary_op(
    op: BinaryOperator,
    left_val: &FormulaValue,
    right_val: &FormulaValue,
) -> FormulaResult<FormulaValue> {
    // Propagate errors
    if let Some(e) = left_val.get_error() {
        return Ok(FormulaValue::Error(e));
    }
    if let Some(e) = right_val.get_error() {
        return Ok(FormulaValue::Error(e));
    }

    match op {
        // Arithmetic operators
        BinaryOperator::Add => {
            let (Some(l), Some(r)) = (left_val.as_number(), right_val.as_number()) else {
                return Ok(FormulaValue::Error(CellError::Value));
            };
            Ok(FormulaValue::Number(l + r))
        }
        BinaryOperator::Subtract => {
            let (Some(l), Some(r)) = (left_val.as_number(), right_val.as_number()) else {
                return Ok(FormulaValue::Error(CellError::Value));
            };
            Ok(FormulaValue::Number(l - r))
        }
        BinaryOperator::Multiply => {
            let (Some(l), Some(r)) = (left_val.as_number(), right_val.as_number()) else {
                return Ok(FormulaValue::Error(CellError::Value));
            };
            Ok(FormulaValue::Number(l * r))
        }
        BinaryOperator::Divide => {
            let (Some(l), Some(r)) = (left_val.as_number(), right_val.as_number()) else {
                return Ok(FormulaValue::Error(CellError::Value));
            };
            if r == 0.0 {
                Ok(FormulaValue::Error(CellError::Div0))
            } else {
                Ok(FormulaValue::Number(l / r))
            }
        }
        BinaryOperator::Power => {
            let (Some(l), Some(r)) = (left_val.as_number(), right_val.as_number()) else {
                return Ok(FormulaValue::Error(CellError::Value));
            };
            if l == 0.0 && r == 0.0 {
                return Ok(FormulaValue::Error(CellError::Num));
            }
            let result = l.powf(r);
            if result.is_nan() || result.is_infinite() {
                Ok(FormulaValue::Error(CellError::Num))
            } else {
                Ok(FormulaValue::Number(result))
            }
        }
        // Comparison operators
        BinaryOperator::Equal => Ok(FormulaValue::Boolean(
            compare_values(left_val, right_val) == 0,
        )),
        BinaryOperator::NotEqual => Ok(FormulaValue::Boolean(
            compare_values(left_val, right_val) != 0,
        )),
        BinaryOperator::LessThan => Ok(FormulaValue::Boolean(
            compare_values(left_val, right_val) < 0,
        )),
        BinaryOperator::LessEqual => Ok(FormulaValue::Boolean(
            compare_values(left_val, right_val) <= 0,
        )),
        BinaryOperator::GreaterThan => Ok(FormulaValue::Boolean(
            compare_values(left_val, right_val) > 0,
        )),
        BinaryOperator::GreaterEqual => Ok(FormulaValue::Boolean(
            compare_values(left_val, right_val) >= 0,
        )),

        // Concatenation
        BinaryOperator::Concat => {
            let l = left_val.as_string();
            let r = right_val.as_string();
            Ok(FormulaValue::String(l + &r))
        }

        // Range operators (these shouldn't normally reach evaluation)
        BinaryOperator::Range | BinaryOperator::Union | BinaryOperator::Intersect => Err(
            FormulaError::Evaluation("Range operators not supported in this context".into()),
        ),
    }
}

/// Evaluate a binary operation
fn evaluate_binary_op(
    op: BinaryOperator,
    left: &FormulaExpr,
    right: &FormulaExpr,
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    let left_val = evaluate(left, ctx)?;
    let right_val = evaluate(right, ctx)?;

    if is_array(&left_val) || is_array(&right_val) {
        return Ok(combine(&[&left_val, &right_val], |cells| {
            apply_scalar_binary_op(op, cells[0], cells[1])
                .unwrap_or(FormulaValue::Error(CellError::Value))
        }));
    }

    apply_scalar_binary_op(op, &left_val, &right_val)
}

/// Compare two values for ordering (Excel-style comparison)
fn compare_values(left: &FormulaValue, right: &FormulaValue) -> i32 {
    // Coerce Empty depending on what it's being compared against:
    // Empty vs number → 0.0, Empty vs string → "", Empty vs bool → FALSE
    let empty_num = FormulaValue::Number(0.0);
    let empty_str = FormulaValue::String(String::new());
    let empty_bool = FormulaValue::Boolean(false);

    let left = match left {
        FormulaValue::Empty => match right {
            FormulaValue::String(_) => &empty_str,
            FormulaValue::Boolean(_) => &empty_bool,
            _ => &empty_num,
        },
        v => v,
    };
    let right = match right {
        FormulaValue::Empty => match left {
            FormulaValue::String(_) => &empty_str,
            FormulaValue::Boolean(_) => &empty_bool,
            _ => &empty_num,
        },
        v => v,
    };

    match (left, right) {
        // Numbers compare numerically
        (FormulaValue::Number(l), FormulaValue::Number(r)) => {
            if l < r {
                -1
            } else if l > r {
                1
            } else {
                0
            }
        }

        // Strings compare case-insensitively
        (FormulaValue::String(l), FormulaValue::String(r)) => {
            l.to_lowercase().cmp(&r.to_lowercase()) as i32
        }

        // Booleans: FALSE < TRUE
        (FormulaValue::Boolean(l), FormulaValue::Boolean(r)) => (*l as i32) - (*r as i32),

        // Mixed types: number < string < boolean
        // (In Excel, numbers are less than text which is less than boolean/logical)
        (FormulaValue::Number(_), FormulaValue::String(_)) => -1,
        (FormulaValue::String(_), FormulaValue::Number(_)) => 1,
        (FormulaValue::Number(_), FormulaValue::Boolean(_)) => -1,
        (FormulaValue::Boolean(_), FormulaValue::Number(_)) => 1,
        (FormulaValue::String(_), FormulaValue::Boolean(_)) => -1,
        (FormulaValue::Boolean(_), FormulaValue::String(_)) => 1,

        // Errors are equal to themselves
        (FormulaValue::Error(l), FormulaValue::Error(r)) => (l.code() as i32) - (r.code() as i32),

        // Other cases
        _ => 0,
    }
}

fn negate_scalar_value(value: &FormulaValue) -> FormulaValue {
    match value {
        FormulaValue::Error(e) => FormulaValue::Error(*e),
        _ => match value.as_number() {
            Some(n) => {
                let negated = -n;
                FormulaValue::Number(if negated == 0.0 { 0.0 } else { negated })
            }
            None => FormulaValue::Error(CellError::Value),
        },
    }
}

/// Evaluate a unary operation
fn evaluate_unary_op(
    op: UnaryOperator,
    operand: &FormulaExpr,
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    if matches!(
        op,
        UnaryOperator::SpillRange | UnaryOperator::ImplicitIntersection
    ) {
        // Both work on the reference rather than on the values in it.
        return match reference::resolve(operand, ctx) {
            Some(Ok(_)) => {
                let whole = FormulaExpr::UnaryOp {
                    op,
                    operand: Box::new(operand.clone()),
                };
                Ok(match reference::resolve(&whole, ctx) {
                    Some(Ok(source)) => ctx.read(source),
                    Some(Err(error)) => FormulaValue::Error(error),
                    None => FormulaValue::Error(CellError::Ref),
                })
            }
            Some(Err(error)) => Ok(FormulaValue::Error(error)),
            // `@` on a computed array keeps its first value.
            None => {
                let value = evaluate(operand, ctx)?;
                Ok(
                    if op == UnaryOperator::ImplicitIntersection && is_array(&value) {
                        View::new(&value).at(0, 0).clone()
                    } else {
                        value
                    },
                )
            }
        };
    }

    let value = evaluate(operand, ctx)?;
    if matches!(op, UnaryOperator::Paren | UnaryOperator::Plus) && is_array(&value) {
        return Ok(value);
    }
    let apply = |value: &FormulaValue| match op {
        UnaryOperator::Negate => negate_scalar_value(value),
        // Unary plus turns text and booleans into numbers where it can.
        UnaryOperator::Plus => value
            .as_number()
            .map_or_else(|| value.clone(), FormulaValue::Number),
        UnaryOperator::Percent => match (value.get_error(), value.as_number()) {
            (Some(error), _) => FormulaValue::Error(error),
            (None, Some(number)) => FormulaValue::Number(number / 100.0),
            (None, None) => FormulaValue::Error(CellError::Value),
        },
        _ => value.clone(),
    };
    Ok(if is_array(&value) {
        combine(&[&value], |cells| apply(cells[0]))
    } else {
        apply(&value)
    })
}

/// A range argument that is only read as far as the function needs it.
enum Operand {
    Reference(RangeSource),
    Value(FormulaValue),
}

impl Operand {
    fn new(expr: &FormulaExpr, ctx: &EvaluationContext) -> FormulaResult<Self> {
        Ok(match reference::resolve(expr, ctx) {
            Some(Ok(source)) => Self::Reference(source),
            Some(Err(error)) => Self::Value(FormulaValue::Error(error)),
            None => Self::Value(evaluate(expr, ctx)?),
        })
    }

    fn error(&self) -> Option<CellError> {
        match self {
            Self::Reference(_) => None,
            Self::Value(value) => value.get_error(),
        }
    }

    fn dims(&self) -> (usize, usize) {
        match self {
            Self::Reference(source) => (source.rows(), source.cols()),
            Self::Value(value) => View::new(value).dims(),
        }
    }

    /// One row or one column, as an operand of its own.
    fn line(&self, row: Option<usize>, col: Option<usize>) -> Self {
        match self {
            Self::Reference(source) => {
                let mut source = source.clone();
                if let Some(row) = row {
                    source.start_row += row as u32;
                    source.end_row = source.start_row;
                }
                if let Some(col) = col {
                    source.start_col += col as u16;
                    source.end_col = source.start_col;
                }
                Self::Reference(source)
            }
            Self::Value(value) => {
                let view = View::new(value);
                let (stored_rows, stored_cols) = view.stored();
                let rows = row.map_or(0..stored_rows, |row| row..row + 1);
                let data = rows
                    .map(|row| {
                        let cols = col.map_or(0..stored_cols, |col| col..col + 1);
                        cols.map(|col| view.at(row, col).clone()).collect()
                    })
                    .collect();
                let (rows, cols) = view.dims();
                let one = |fixed: Option<usize>, len: usize| if fixed.is_some() { 1 } else { len };
                Self::Value(from_stored(data, one(row, rows), one(col, cols), None))
            }
        }
    }

    fn into_value(self, ctx: &EvaluationContext) -> FormulaValue {
        match self {
            Self::Reference(source) => ctx.read(source),
            Self::Value(value) => match View::new(&value).dims() {
                (1, 1) => View::new(&value).at(0, 0).clone(),
                _ => value,
            },
        }
    }

    /// Position of `wanted` in this row or column.
    fn find(
        &self,
        wanted: &FormulaValue,
        mode: Mode,
        last_first: bool,
        ctx: &EvaluationContext,
    ) -> Option<usize> {
        let mode = match wanted {
            FormulaValue::String(text)
                if mode == Mode::Wildcard && Pattern::has_wildcard_syntax(text) =>
            {
                mode
            }
            _ if mode == Mode::Wildcard => Mode::Exact,
            _ => mode,
        };
        match self {
            Self::Reference(source) if mode == Mode::Exact && !last_first => {
                find_in_reference(wanted, source, ctx)
            }
            Self::Reference(source) => {
                let values = ctx.read_range(source.clone());
                find(wanted, &View::new(&values), mode, last_first)
            }
            Self::Value(value) => find(wanted, &View::new(value), mode, last_first),
        }
    }
}

/// MATCH, XMATCH, VLOOKUP, HLOOKUP and XLOOKUP.
fn evaluate_lookup(
    name: &str,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    let error = |error: CellError| Ok(FormulaValue::Error(error));
    let wanted = evaluate(&args[0], ctx)?;
    if let Some(e) = wanted.get_error() {
        return error(e);
    }
    let table = Operand::new(&args[1], ctx)?;
    if let Some(e) = table.error() {
        return error(e);
    }
    let (rows, cols) = table.dims();
    // An option that is missing, empty or not a number takes its default.
    let option = |index: usize, default: f64| -> FormulaResult<Result<f64, CellError>> {
        Ok(match args.get(index) {
            // `VLOOKUP(x,table,2,)` asks for an exact match, unlike `VLOOKUP(x,table,2)`.
            Some(FormulaExpr::Empty) if matches!(name, "MATCH" | "VLOOKUP" | "HLOOKUP") => Ok(0.0),
            None | Some(FormulaExpr::Empty) => Ok(default),
            Some(arg) => match evaluate(arg, ctx)? {
                FormulaValue::Error(error) => Err(error),
                value => value
                    .as_number()
                    .or_else(|| value.as_bool().map(f64::from))
                    .ok_or(CellError::Value),
            },
        })
    };

    match name {
        "MATCH" | "XMATCH" => {
            let match_type = match option(2, if name == "MATCH" { 1.0 } else { 0.0 })? {
                Ok(value) => value.trunc() as i64,
                Err(e) => return error(e),
            };
            let search = match option(3, 1.0)? {
                Ok(value) => value.trunc() as i64,
                Err(e) => return error(e),
            };
            if rows != 1 && cols != 1 {
                return error(if name == "MATCH" {
                    CellError::Na
                } else {
                    CellError::Value
                });
            }
            let mode = match (name, match_type) {
                ("MATCH", 0) | (_, 2) if name == "MATCH" || match_type == 2 => Mode::Wildcard,
                ("MATCH", 1..) => Mode::Ascending,
                ("MATCH", _) => Mode::Descending,
                (_, 0) => Mode::Exact,
                (_, -1) => Mode::NextSmaller,
                (_, 1) => Mode::NextLarger,
                _ => return error(CellError::Value),
            };
            Ok(for_each_value(&wanted, |wanted| {
                match table.find(wanted, mode, search == -1, ctx) {
                    Some(position) => FormulaValue::Number((position + 1) as f64),
                    None => FormulaValue::Error(CellError::Na),
                }
            }))
        }
        "VLOOKUP" | "HLOOKUP" => {
            let index = evaluate(&args[2], ctx)?;
            let mode = match option(3, 1.0)? {
                Ok(0.0) => Mode::Wildcard,
                Ok(_) => Mode::Ascending,
                Err(e) => return error(e),
            };
            let vertical = name == "VLOOKUP";
            let keys = if vertical {
                table.line(None, Some(0))
            } else {
                table.line(Some(0), None)
            };
            let width = if vertical { cols } else { rows };
            let look_up = |wanted: &FormulaValue, index: &FormulaValue| {
                if let Some(e) = wanted.get_error().or(index.get_error()) {
                    return FormulaValue::Error(e);
                }
                let line = match to_i64_trunc(index) {
                    Some(index) if index >= 1 && index as usize <= width => index as usize - 1,
                    Some(1..) => return FormulaValue::Error(CellError::Ref),
                    _ => return FormulaValue::Error(CellError::Value),
                };
                match keys.find(wanted, mode, false, ctx) {
                    Some(at) if vertical => table.line(Some(at), Some(line)).into_value(ctx),
                    Some(at) => table.line(Some(line), Some(at)).into_value(ctx),
                    None => FormulaValue::Error(CellError::Na),
                }
            };
            Ok(if is_array(&wanted) || is_array(&index) {
                combine(&[&wanted, &index], |cells| look_up(cells[0], cells[1]))
            } else {
                look_up(&wanted, &index)
            })
        }
        _ => {
            let results = Operand::new(&args[2], ctx)?;
            if let Some(e) = results.error() {
                return error(e);
            }
            let mode = match option(4, 0.0)? {
                Ok(0.0) => Mode::Exact,
                Ok(-1.0) => Mode::NextSmaller,
                Ok(1.0) => Mode::NextLarger,
                Ok(2.0) => Mode::Wildcard,
                Ok(_) => return error(CellError::Value),
                Err(e) => return error(e),
            };
            let search = match option(5, 1.0)? {
                Ok(value) => value,
                Err(e) => return error(e),
            };
            let (result_rows, result_cols) = results.dims();
            let vertical = cols == 1 && result_rows == rows;
            let horizontal = rows == 1 && result_cols == cols;
            if !vertical && !horizontal {
                return error(CellError::Value);
            }
            let look_up = |wanted: &FormulaValue| -> Option<FormulaValue> {
                let at = table.find(wanted, mode, search == -1.0, ctx)?;
                let line = if vertical {
                    results.line(Some(at), None)
                } else {
                    results.line(None, Some(at))
                };
                Some(line.into_value(ctx))
            };
            let missing = || match args.get(3) {
                None | Some(FormulaExpr::Empty) => error(CellError::Na),
                Some(arg) => evaluate(arg, ctx),
            };
            if !is_array(&wanted) {
                return look_up(&wanted).map_or_else(missing, Ok);
            }
            let missing = missing()?;
            Ok(for_each_value(&wanted, |wanted| {
                let found = look_up(wanted).unwrap_or_else(|| missing.clone());
                View::new(&found).at(0, 0).clone()
            }))
        }
    }
}

fn for_each_value(
    value: &FormulaValue,
    mut f: impl FnMut(&FormulaValue) -> FormulaValue,
) -> FormulaValue {
    if !is_array(value) {
        return f(value);
    }
    combine(&[value], |cells| match cells[0] {
        FormulaValue::Error(error) => FormulaValue::Error(*error),
        cell => f(cell),
    })
}

/// Evaluate an external add-in function call (`[N]!Name(args)`) by delegating to the host's
/// `external_fn` callback. Args are evaluated then stringified. Unresolved calls bubble up so
/// workbook calculation can preserve the formula cell's cached value.
fn evaluate_external_function(
    book: &str,
    name: &str,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    let mut arg_strings = Vec::with_capacity(args.len());
    for arg in args {
        let value = evaluate(arg, ctx)?;
        if let FormulaValue::Error(e) = value {
            return Ok(FormulaValue::Error(e));
        }
        arg_strings.push(external_arg_to_string(&value));
    }

    match ctx.external_fn {
        Some(handler) => handler(book, name, &arg_strings)
            .ok_or_else(|| FormulaError::ExternalFunctionUnresolved(format!("[{book}]!{name}"))),
        None => Err(FormulaError::ExternalFunctionUnresolved(format!(
            "[{book}]!{name}"
        ))),
    }
}

/// Render an evaluated argument as the string the host callback receives.
fn external_arg_to_string(value: &FormulaValue) -> String {
    match value {
        FormulaValue::String(s) => s.clone(),
        FormulaValue::Number(n) => {
            if n.fract() == 0.0 && n.is_finite() {
                format!("{}", *n as i64)
            } else {
                format!("{}", n)
            }
        }
        FormulaValue::Boolean(b) => {
            if *b {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }
        }
        FormulaValue::Empty => String::new(),
        // Errors are returned early above; arrays aren't expected as add-in args.
        _ => String::new(),
    }
}

fn evaluate_function(
    name: &str,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    // Files store newer functions as `_xlfn.IFS` or `_xlfn._xlws.FILTER`.
    let lookup_name = name.strip_prefix("_XLFN.").unwrap_or(name);
    let lookup_name = lookup_name.strip_prefix("_XLWS.").unwrap_or(lookup_name);

    if let Some(local) = ctx.local(name) {
        return call_value(local, args, ctx);
    }
    let Some(func) = crate::functions::registry().get(lookup_name) else {
        // A defined name can hold a LAMBDA: =Margin(B2, C2).
        return match ctx.resolve_named_range(name)? {
            FormulaValue::Error(CellError::Name) => Ok(FormulaValue::Error(CellError::Name)),
            value => call_value(&value, args, ctx),
        };
    };

    // Check argument count
    if args.len() < func.min_args {
        return Err(FormulaError::ArgumentCount {
            function: name.to_string(),
            expected: format!("at least {}", func.min_args),
            actual: args.len(),
        });
    }
    if let Some(max) = func.max_args {
        if args.len() > max {
            return Err(FormulaError::ArgumentCount {
                function: name.to_string(),
                expected: format!("at most {}", max),
                actual: args.len(),
            });
        }
    }

    // These decide which arguments to evaluate, or need the reference itself.
    match lookup_name {
        "IF" => return evaluate_if(args, ctx),
        "IFERROR" => return evaluate_if_error(args, ctx, FormulaValue::is_error),
        "IFNA" => {
            return evaluate_if_error(args, ctx, |value| value.get_error() == Some(CellError::Na))
        }
        "IFS" => return evaluate_ifs(args, ctx),
        "SWITCH" => return evaluate_switch(args, ctx),
        "CHOOSE" => return evaluate_choose(args, ctx),
        "LET" => return lambda::evaluate_let(args, ctx),
        "LAMBDA" => return Ok(lambda::evaluate_lambda(args, ctx)),
        "ISOMITTED" => return Ok(lambda::evaluate_is_omitted(&args[0], ctx)),
        "MAP" | "REDUCE" | "SCAN" | "BYROW" | "BYCOL" | "MAKEARRAY" => {
            return lambda::evaluate_with_lambda(lookup_name, args, ctx);
        }
        "MATCH" | "XMATCH" | "VLOOKUP" | "HLOOKUP" | "XLOOKUP" => {
            return evaluate_lookup(lookup_name, args, ctx)
        }
        "AREAS" => return evaluate_areas(args, ctx),
        // FORMULATEXT needs the cell, not its value.
        "FORMULATEXT" => return evaluate_formulatext(args, ctx),
        "GETPIVOTDATA" => return evaluate_getpivotdata(args, ctx),
        "ISFORMULA" => {
            if let Some(result) = evaluate_isformula(args, ctx) {
                return result;
            }
        }
        "OFFSET" | "INDIRECT" | "INDEX" => {
            let call = FormulaExpr::Function {
                name: lookup_name.to_string(),
                args: args.to_vec(),
            };
            match reference::resolve(&call, ctx) {
                Some(Ok(source)) => return Ok(ctx.read(source)),
                // INDEX also takes arrays, both to index and as positions.
                Some(Err(CellError::Value)) | None if lookup_name == "INDEX" => {}
                Some(Err(error)) => return Ok(FormulaValue::Error(error)),
                // OFFSET of something that isn't a reference.
                None => {
                    let error = evaluate(&args[0], ctx)?.get_error();
                    return Ok(FormulaValue::Error(error.unwrap_or(CellError::Value)));
                }
            }
        }
        "ROWS" | "COLUMNS" | "ROW" | "COLUMN" => {
            if let Some(result) = evaluate_position(lookup_name, args, ctx) {
                return Ok(result);
            }
        }
        "ISREF" => {
            return Ok(FormulaValue::Boolean(matches!(
                reference::resolve(&args[0], ctx),
                Some(Ok(_))
            )))
        }
        "SUMIF" | "AVERAGEIF" if args.len() == 3 => {
            if let Some(result) = evaluate_single_condition(func, args, ctx) {
                return result;
            }
        }
        _ => {}
    }

    let each_sheet: Vec<FormulaExpr>;
    let args = match sheets::spread(lookup_name, args, ctx) {
        Some(spread) => {
            each_sheet = spread;
            &each_sheet
        }
        None => args,
    };
    let mut values = Vec::with_capacity(args.len());
    for arg in args {
        let value = evaluate(arg, ctx)?;
        let is_scalar = matches!(
            value,
            FormulaValue::Empty | FormulaValue::Boolean(_) | FormulaValue::String(_)
        );
        values.push(if is_scalar && reference::resolve(arg, ctx).is_none() {
            shape::typed_in(lookup_name, value)
        } else {
            value
        });
    }
    if matches!(lookup_name, "SUBTOTAL" | "AGGREGATE") {
        leave_out_subtotals(lookup_name, &mut values, ctx);
    }
    shape::call(lookup_name, values, |values| {
        (func.implementation)(values, ctx)
    })
}

/// ROW, COLUMN, ROWS and COLUMNS of a reference, which don't need its values.
fn evaluate_position(
    name: &str,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> Option<FormulaValue> {
    let number = |n: usize| FormulaValue::Number(n as f64);
    let Some(arg) = args.first() else {
        return Some(match name {
            "ROW" => number(ctx.current_row as usize + 1),
            _ => number(usize::from(ctx.current_col) + 1),
        });
    };
    let source = match reference::resolve(arg, ctx)? {
        Ok(source) => source,
        Err(error) => return Some(FormulaValue::Error(error)),
    };
    let first_row = source.start_row as usize + 1;
    let first_col = usize::from(source.start_col) + 1;
    let data: Vec<Vec<FormulaValue>> = match name {
        "ROWS" => return Some(number(source.rows())),
        "COLUMNS" => return Some(number(source.cols())),
        "ROW" if source.rows() == 1 => return Some(number(first_row)),
        "COLUMN" if source.cols() == 1 => return Some(number(first_col)),
        "ROW" => (0..source.rows())
            .map(|row| vec![number(first_row + row)])
            .collect(),
        _ => vec![(0..source.cols())
            .map(|col| number(first_col + col))
            .collect()],
    };
    Some(FormulaValue::Array {
        data: data.into(),
        source: None,
    })
}

/// SUMIF and AVERAGEIF read as many values as there are criteria cells, starting at
/// the first cell of the third argument: `SUMIF(A:A,"x",C1)` adds up column C.
fn evaluate_single_condition(
    func: &crate::functions::FunctionDef,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> Option<FormulaResult<FormulaValue>> {
    let range = reference::resolve(&args[0], ctx)?.ok()?;
    let values = reference::resolve(&args[2], ctx)?.ok()?;
    if (range.rows(), range.cols()) == (values.rows(), values.cols()) {
        return None;
    }
    let end_row = values.start_row.checked_add(range.rows() as u32 - 1)?;
    let end_col = values.start_col.checked_add(range.cols() as u16 - 1)?;
    if end_row >= duke_sheets_core::MAX_ROWS || end_col >= duke_sheets_core::MAX_COLS {
        return Some(Ok(FormulaValue::Error(CellError::Ref)));
    }
    let criterion = match evaluate(&args[1], ctx) {
        Ok(criterion) => criterion,
        Err(error) => return Some(Err(error)),
    };
    let values = RangeSource {
        end_row,
        end_col,
        ..values
    };
    let call = vec![ctx.read_range(range), criterion, ctx.read_range(values)];
    Some(shape::call(func.name, call, |values| {
        (func.implementation)(values, ctx)
    }))
}

/// SUBTOTAL and AGGREGATE skip cells that hold other subtotals, so a grand total
/// over a statement doesn't count its sections twice. They also skip filtered rows
/// and, on request, hidden ones.
fn leave_out_subtotals(name: &str, values: &mut [FormulaValue], ctx: &EvaluationContext) {
    let number = |index: usize| {
        values
            .get(index)
            .and_then(|value| value.as_number())
            .unwrap_or(0.0) as i64
    };
    let (nested, hidden, first) = match name {
        "SUBTOTAL" => (true, number(0) > 100, 1),
        _ => (
            matches!(number(1), 0..=3),
            matches!(number(1), 1 | 3 | 5 | 7),
            2,
        ),
    };
    for value in values.iter_mut().skip(first) {
        let Some(source) = value.source().cloned() else {
            continue;
        };
        let Some(sheet) = ctx
            .workbook
            .and_then(|workbook| workbook.worksheet(source.sheet))
        else {
            continue;
        };
        let filter = sheet
            .auto_filter()
            .filter(|filter| !filter.filter_columns.is_empty());
        let filtered = |row: u32| {
            name == "SUBTOTAL"
                && filter.is_some_and(|filter| {
                    (filter.range.start.row..=filter.range.end.row).contains(&row)
                })
        };
        let left_out_row = |row: u32| sheet.is_row_hidden(row) && (hidden || filtered(row));
        let is_subtotal = |row: u32, col: u16| {
            nested
                && sheet.get_formula_at(row, col).is_some_and(|formula| {
                    let formula = formula.to_ascii_uppercase();
                    formula.contains("SUBTOTAL(") || formula.contains("AGGREGATE(")
                })
        };
        let grid = match &*value {
            FormulaValue::Array { data, .. } => data,
            FormulaValue::Sparse(array) => &array.data,
            _ => continue,
        };
        let mut left_out = Vec::new();
        for (row, cells) in grid.iter().enumerate() {
            let sheet_row = source.start_row + row as u32;
            let whole_row = left_out_row(sheet_row);
            for col in 0..cells.len() {
                if whole_row || is_subtotal(sheet_row, source.start_col + col as u16) {
                    left_out.push((row, col));
                }
            }
        }
        if left_out.is_empty() {
            continue;
        }
        let mut rows = grid.clone().into_rows();
        for (row, col) in left_out {
            rows[row][col] = FormulaValue::Empty;
        }
        match value {
            FormulaValue::Array { data, .. } => *data = rows.into(),
            FormulaValue::Sparse(array) => array.data = rows.into(),
            _ => {}
        }
    }
}

fn evaluate_getpivotdata(
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    if args.len() < 2 || args.len() % 2 != 0 {
        return Ok(FormulaValue::Error(CellError::Value));
    }
    let mut values = Vec::with_capacity(args.len());
    for (index, arg) in args.iter().enumerate() {
        if index == 1 {
            let source = match reference::resolve(arg, ctx) {
                Some(Ok(source)) => source,
                Some(Err(error)) => return Ok(FormulaValue::Error(error)),
                None => return Ok(FormulaValue::Error(CellError::Ref)),
            };
            values.push(FormulaValue::Array {
                data: Grid::default(),
                source: Some(Box::new(source)),
            });
        } else {
            values.push(evaluate(arg, ctx)?);
        }
    }
    crate::functions::lookup_extra::fn_getpivotdata(&values, ctx)
}

/// IF evaluates the condition and only the selected branch, unless the condition is
/// an array. Argument counts are validated by evaluate_function before dispatch.
fn evaluate_if(args: &[FormulaExpr], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    let truth = |condition: &FormulaValue| match condition {
        FormulaValue::Boolean(b) => Ok(*b),
        FormulaValue::Number(n) => Ok(*n != 0.0),
        FormulaValue::Empty => Ok(false),
        FormulaValue::Error(e) => Err(*e),
        _ => Err(CellError::Value),
    };
    let otherwise = || {
        args.get(2)
            .map_or(Ok(FormulaValue::Boolean(false)), |arg| evaluate(arg, ctx))
    };

    let condition = evaluate(&args[0], ctx)?;
    if is_array(&condition) {
        let (yes, no) = (evaluate(&args[1], ctx)?, otherwise()?);
        return Ok(combine(&[&condition, &yes, &no], |cells| {
            match truth(cells[0]) {
                Ok(true) => cells[1].clone(),
                Ok(false) => cells[2].clone(),
                Err(error) => FormulaValue::Error(error),
            }
        }));
    }
    match truth(&condition) {
        Ok(true) => evaluate(&args[1], ctx),
        Ok(false) => otherwise(),
        Err(error) => Ok(FormulaValue::Error(error)),
    }
}

/// IFERROR and IFNA.
fn evaluate_if_error(
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
    replace: impl Fn(&FormulaValue) -> bool,
) -> FormulaResult<FormulaValue> {
    let value = match evaluate(&args[0], ctx) {
        Ok(value) => value,
        // A formula that can't be evaluated shows as #VALUE!, so treat it as one.
        Err(error @ FormulaError::ExternalFunctionUnresolved(_)) => return Err(error),
        Err(_) => FormulaValue::Error(CellError::Value),
    };
    if is_array(&value) {
        let alternative = evaluate(&args[1], ctx)?;
        return Ok(combine(&[&value, &alternative], |cells| {
            if replace(cells[0]) {
                cells[1].clone()
            } else {
                cells[0].clone()
            }
        }));
    }
    if replace(&value) {
        evaluate(&args[1], ctx)
    } else {
        Ok(value)
    }
}

fn evaluate_ifs(args: &[FormulaExpr], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    if args.len() < 2 || args.len() % 2 != 0 {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    for pair in args.chunks_exact(2) {
        let condition = evaluate(&pair[0], ctx)?;
        match eval_ifs_condition(&condition) {
            Ok(true) => return evaluate(&pair[1], ctx),
            Ok(false) => {}
            Err(e) => return Ok(FormulaValue::Error(e)),
        }
    }

    Ok(FormulaValue::Error(CellError::Na))
}

fn evaluate_switch(args: &[FormulaExpr], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    if args.len() < 3 {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    let expression = evaluate(&args[0], ctx)?;
    if let FormulaValue::Error(e) = expression {
        return Ok(FormulaValue::Error(e));
    }

    let remaining = args.len() - 1;
    let has_default = remaining % 2 == 1;
    let num_pairs = remaining / 2;

    for pair_idx in 0..num_pairs {
        let value_idx = 1 + pair_idx * 2;
        let value = evaluate(&args[value_idx], ctx)?;
        if let FormulaValue::Error(e) = value {
            return Ok(FormulaValue::Error(e));
        }
        if switch_values_match(&expression, &value) {
            return evaluate(&args[value_idx + 1], ctx);
        }
    }

    if has_default {
        evaluate(args.last().unwrap(), ctx)
    } else {
        Ok(FormulaValue::Error(CellError::Na))
    }
}

fn evaluate_choose(args: &[FormulaExpr], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    if args.len() < 2 {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    let index_arg = evaluate(&args[0], ctx)?;
    if let FormulaValue::Error(e) = index_arg {
        return Ok(FormulaValue::Error(e));
    }

    let Some(index) = to_i64_trunc(&index_arg) else {
        return Ok(FormulaValue::Error(CellError::Value));
    };

    let num_values = args.len() - 1;
    if index < 1 || index as usize > num_values {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    evaluate(&args[index as usize], ctx)
}

/// FORMULATEXT requires special handling: it needs the raw cell reference
/// expression to look up the formula text, not the evaluated cell value.
fn evaluate_formulatext(
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    let arg = &args[0];

    // Extract cell coordinates from the reference expression
    let (sheet_name, row, col) = match arg {
        FormulaExpr::CellRef(cell_ref) => (
            cell_ref.sheet.as_deref(),
            cell_ref.address.row,
            cell_ref.address.col,
        ),
        FormulaExpr::RangeRef(range_ref) => {
            // For ranges, use the upper-left cell (per Excel docs)
            (
                range_ref.sheet.as_deref(),
                range_ref.range.start.row,
                range_ref.range.start.col,
            )
        }
        FormulaExpr::Error(e) => return Ok(FormulaValue::Error(*e)),
        // For non-reference expressions, evaluate and propagate errors or return #N/A
        _ => {
            return match evaluate(arg, ctx)? {
                FormulaValue::Error(e) => Ok(FormulaValue::Error(e)),
                _ => Ok(FormulaValue::Error(CellError::Na)),
            };
        }
    };

    let workbook = match ctx.workbook {
        Some(wb) => wb,
        None => return Ok(FormulaValue::Error(CellError::Na)),
    };

    let sheet_idx = match sheet_name {
        Some(name) => match workbook.sheet_index(name) {
            Some(idx) => idx,
            None => return Ok(FormulaValue::Error(CellError::Na)),
        },
        None => ctx.current_sheet,
    };

    let worksheet = match workbook.worksheet(sheet_idx) {
        Some(ws) => ws,
        None => return Ok(FormulaValue::Error(CellError::Na)),
    };

    match worksheet.get_formula_at(row, col) {
        Some(formula) => Ok(FormulaValue::String(formula.to_string())),
        None => Ok(FormulaValue::Error(CellError::Na)),
    }
}

fn evaluate_isformula(
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> Option<FormulaResult<FormulaValue>> {
    let workbook = ctx.workbook?;
    let arg = args.first()?;
    let (sheet_name, row, col) = match arg {
        FormulaExpr::CellRef(cell_ref) => (
            cell_ref.sheet.as_deref(),
            cell_ref.address.row,
            cell_ref.address.col,
        ),
        FormulaExpr::RangeRef(range_ref) => (
            range_ref.sheet.as_deref(),
            range_ref.range.start.row,
            range_ref.range.start.col,
        ),
        _ => return None,
    };

    let sheet_idx = ctx.resolve_sheet_index(sheet_name, workbook).ok()?;
    let worksheet = workbook.worksheet(sheet_idx)?;
    Some(Ok(FormulaValue::Boolean(
        worksheet.get_formula_at(row, col).is_some(),
    )))
}

/// AREAS needs the raw AST to count how many separate reference areas the
/// argument contains. A Union binary-op (`(A1:B2,C3:D4)`) contributes the sum
/// of its children; all other reference-like nodes count as 1 area.
fn evaluate_areas(args: &[FormulaExpr], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    fn count_areas(expr: &FormulaExpr, ctx: &EvaluationContext) -> Result<u32, CellError> {
        match expr {
            FormulaExpr::CellRef(_) | FormulaExpr::RangeRef(_) | FormulaExpr::NameRef(_) => Ok(1),
            FormulaExpr::BinaryOp {
                op: BinaryOperator::Union,
                left,
                right,
            } => Ok(count_areas(left, ctx)? + count_areas(right, ctx)?),
            // Intersect and Range each produce a single contiguous area
            FormulaExpr::BinaryOp {
                op: BinaryOperator::Intersect | BinaryOperator::Range,
                ..
            } => Ok(1),
            FormulaExpr::Error(e) => Err(*e),
            other => {
                // Evaluate and propagate errors; any non-error result is 1 area.
                match evaluate(other, ctx) {
                    Ok(FormulaValue::Error(e)) => Err(e),
                    Err(_) => Ok(1),
                    _ => Ok(1),
                }
            }
        }
    }

    let arg = args.first().ok_or(FormulaError::ArgumentCount {
        function: "AREAS".into(),
        expected: "1".into(),
        actual: 0,
    })?;

    match count_areas(arg, ctx) {
        Ok(count) => Ok(FormulaValue::Number(f64::from(count))),
        Err(e) => Ok(FormulaValue::Error(e)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::parse_formula;

    fn eval(formula: &str) -> FormulaResult<FormulaValue> {
        let ast = parse_formula(formula)?;
        let ctx = EvaluationContext::simple();
        evaluate(&ast, &ctx)
    }

    #[test]
    fn test_evaluate_number() {
        assert_eq!(eval("=42").unwrap(), FormulaValue::Number(42.0));
        assert_eq!(eval("=3.14").unwrap(), FormulaValue::Number(3.14));
    }

    #[test]
    fn test_evaluate_string() {
        assert_eq!(
            eval("=\"Hello\"").unwrap(),
            FormulaValue::String("Hello".into())
        );
    }

    #[test]
    fn test_evaluate_boolean() {
        assert_eq!(eval("=TRUE").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=FALSE").unwrap(), FormulaValue::Boolean(false));
    }

    #[test]
    fn test_evaluate_arithmetic() {
        assert_eq!(eval("=1+2").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=10-3").unwrap(), FormulaValue::Number(7.0));
        assert_eq!(eval("=4*5").unwrap(), FormulaValue::Number(20.0));
        assert_eq!(eval("=20/4").unwrap(), FormulaValue::Number(5.0));
        assert_eq!(eval("=2^10").unwrap(), FormulaValue::Number(1024.0));
    }

    #[test]
    fn test_evaluate_precedence() {
        assert_eq!(eval("=1+2*3").unwrap(), FormulaValue::Number(7.0));
        assert_eq!(eval("=(1+2)*3").unwrap(), FormulaValue::Number(9.0));
        assert_eq!(eval("=2+3*4-5").unwrap(), FormulaValue::Number(9.0));
    }

    #[test]
    fn test_evaluate_unary() {
        assert_eq!(eval("=-5").unwrap(), FormulaValue::Number(-5.0));
        assert_eq!(eval("=50%").unwrap(), FormulaValue::Number(0.5));
        assert_eq!(eval("=--5").unwrap(), FormulaValue::Number(5.0));
        assert_eq!(
            eval("=--{TRUE;FALSE}").unwrap(),
            FormulaValue::Array {
                data: vec![
                    vec![FormulaValue::Number(1.0)],
                    vec![FormulaValue::Number(0.0)],
                ]
                .into(),
                source: None,
            }
        );
    }

    #[test]
    fn test_evaluate_comparison() {
        assert_eq!(eval("=1<2").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=1>2").unwrap(), FormulaValue::Boolean(false));
        assert_eq!(eval("=5=5").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=5<>5").unwrap(), FormulaValue::Boolean(false));
        assert_eq!(eval("=5<=5").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=5>=6").unwrap(), FormulaValue::Boolean(false));
    }

    #[test]
    fn test_evaluate_concatenation() {
        assert_eq!(
            eval("=\"Hello \"&\"World\"").unwrap(),
            FormulaValue::String("Hello World".into())
        );
        assert_eq!(
            eval("=\"Value: \"&42").unwrap(),
            FormulaValue::String("Value: 42".into())
        );
    }

    #[test]
    fn test_evaluate_division_by_zero() {
        assert_eq!(eval("=1/0").unwrap(), FormulaValue::Error(CellError::Div0));
    }

    #[test]
    fn test_evaluate_error() {
        assert_eq!(
            eval("=#VALUE!").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
    }

    #[test]
    fn test_evaluate_sum() {
        assert_eq!(eval("=SUM(1,2,3)").unwrap(), FormulaValue::Number(6.0));
        assert_eq!(eval("=SUM(1,2,3,4,5)").unwrap(), FormulaValue::Number(15.0));
    }

    #[test]
    fn test_evaluate_average() {
        assert_eq!(eval("=AVERAGE(2,4,6)").unwrap(), FormulaValue::Number(4.0));
    }

    #[test]
    fn test_evaluate_min_max() {
        assert_eq!(eval("=MIN(5,2,8,1)").unwrap(), FormulaValue::Number(1.0));
        assert_eq!(eval("=MAX(5,2,8,1)").unwrap(), FormulaValue::Number(8.0));
    }

    #[test]
    fn test_evaluate_count() {
        assert_eq!(
            eval("=COUNT(1,2,\"a\",3)").unwrap(),
            FormulaValue::Number(3.0)
        );
    }

    #[test]
    fn test_evaluate_if() {
        assert_eq!(eval("=IF(TRUE,1,2)").unwrap(), FormulaValue::Number(1.0));
        assert_eq!(eval("=IF(FALSE,1,2)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(
            eval("=IF(1>0,\"Yes\",\"No\")").unwrap(),
            FormulaValue::String("Yes".into())
        );
    }

    #[test]
    fn test_evaluate_and_or_not() {
        assert_eq!(
            eval("=AND(TRUE,TRUE)").unwrap(),
            FormulaValue::Boolean(true)
        );
        assert_eq!(
            eval("=AND(TRUE,FALSE)").unwrap(),
            FormulaValue::Boolean(false)
        );
        assert_eq!(
            eval("=OR(TRUE,FALSE)").unwrap(),
            FormulaValue::Boolean(true)
        );
        assert_eq!(
            eval("=OR(FALSE,FALSE)").unwrap(),
            FormulaValue::Boolean(false)
        );
        assert_eq!(eval("=NOT(TRUE)").unwrap(), FormulaValue::Boolean(false));
    }

    #[test]
    fn test_evaluate_nested_functions() {
        assert_eq!(
            eval("=SUM(1,IF(TRUE,10,20),3)").unwrap(),
            FormulaValue::Number(14.0)
        );
    }

    #[test]
    fn test_evaluate_array() {
        let result = eval("={1,2,3}").unwrap();
        if let FormulaValue::Array { data: rows, .. } = result {
            assert_eq!(rows.len(), 1);
            assert_eq!(rows[0].len(), 3);
            assert_eq!(rows[0][0], FormulaValue::Number(1.0));
        } else {
            panic!("Expected array");
        }
    }

    #[test]
    fn test_evaluate_complex_formula() {
        // Test a complex real-world formula
        assert_eq!(
            eval("=IF(AND(1>0,2<3),SUM(1,2,3)*2,0)").unwrap(),
            FormulaValue::Number(12.0)
        );
    }

    #[test]
    fn test_text_functions() {
        assert_eq!(eval("=LEN(\"abc\")").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(
            eval("=LEFT(\"abcdef\",2)").unwrap(),
            FormulaValue::String("ab".into())
        );
        assert_eq!(
            eval("=RIGHT(\"abcdef\",3)").unwrap(),
            FormulaValue::String("def".into())
        );
        assert_eq!(
            eval("=MID(\"abcdef\",2,3)").unwrap(),
            FormulaValue::String("bcd".into())
        );
        assert_eq!(
            eval("=LOWER(\"AbC\")").unwrap(),
            FormulaValue::String("abc".into())
        );
        assert_eq!(
            eval("=UPPER(\"AbC\")").unwrap(),
            FormulaValue::String("ABC".into())
        );
        assert_eq!(
            eval("=TRIM(\"  a   b  \" )").unwrap(),
            FormulaValue::String("a b".into())
        );
        assert_eq!(
            eval("=CONCAT(\"a\",1,TRUE)").unwrap(),
            FormulaValue::String("a1TRUE".into())
        );
        assert_eq!(
            eval("=CONCAT({\"a\",\"b\";\"c\",\"d\"})").unwrap(),
            FormulaValue::String("abcd".into())
        );
    }

    #[test]
    fn test_info_functions() {
        assert_eq!(
            eval("=ISBLANK(\"\")").unwrap(),
            FormulaValue::Boolean(false)
        );
        assert_eq!(eval("=ISNUMBER(123)").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=ISTEXT(\"x\")").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=ISERROR(1/0)").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=ISNA(NA())").unwrap(), FormulaValue::Boolean(true));
    }

    #[test]
    fn test_date_functions_1900_system() {
        assert_eq!(
            eval("=DATE(1900,2,29)").unwrap(),
            FormulaValue::Number(60.0)
        );
        assert_eq!(eval("=DATE(1900,3,0)").unwrap(), FormulaValue::Number(60.0));
        assert_eq!(eval("=DATE(1900,3,1)").unwrap(), FormulaValue::Number(61.0));
        assert_eq!(eval("=YEAR(60)").unwrap(), FormulaValue::Number(1900.0));
        assert_eq!(eval("=MONTH(60)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(eval("=DAY(60)").unwrap(), FormulaValue::Number(29.0));
        // Year adjustment (0..1899 => +1900)
        assert_eq!(
            eval("=YEAR(DATE(108,1,2))").unwrap(),
            FormulaValue::Number(2008.0)
        );
    }

    #[test]
    fn test_date_functions_1904_system() {
        use duke_sheets_core::Workbook;

        // Create a workbook with 1904 date system
        let mut wb = Workbook::new();
        wb.settings_mut().date_1904 = true;

        fn eval_1904(formula: &str, wb: &Workbook) -> FormulaResult<FormulaValue> {
            let ast = parse_formula(formula)?;
            let ctx = EvaluationContext::new(Some(wb), 0, 0, 0);
            evaluate(&ast, &ctx)
        }

        // In 1904 system, 1904-01-01 = serial 0
        // So DATE(1904,1,1) should be 0
        assert_eq!(
            eval_1904("=DATE(1904,1,1)", &wb).unwrap(),
            FormulaValue::Number(0.0)
        );
        // DATE(1904,1,2) should be 1
        assert_eq!(
            eval_1904("=DATE(1904,1,2)", &wb).unwrap(),
            FormulaValue::Number(1.0)
        );
        // YEAR/MONTH/DAY should work correctly
        // Serial 0 in 1904 system = 1904-01-01
        assert_eq!(
            eval_1904("=YEAR(0)", &wb).unwrap(),
            FormulaValue::Number(1904.0)
        );
        assert_eq!(
            eval_1904("=MONTH(0)", &wb).unwrap(),
            FormulaValue::Number(1.0)
        );
        assert_eq!(
            eval_1904("=DAY(0)", &wb).unwrap(),
            FormulaValue::Number(1.0)
        );
        // Serial 365 in 1904 system = 1905-01-01 (1904 is a leap year)
        assert_eq!(
            eval_1904("=YEAR(366)", &wb).unwrap(),
            FormulaValue::Number(1905.0)
        );
    }

    #[test]
    fn test_lookup_functions() {
        assert_eq!(
            eval("=INDEX({1,2;3,4},2,1)").unwrap(),
            FormulaValue::Number(3.0)
        );
        assert_eq!(
            eval("=MATCH(2,{1,2,3},0)").unwrap(),
            FormulaValue::Number(2.0)
        );
        assert_eq!(
            eval("=VLOOKUP(2,{1,\"a\";2,\"b\";3,\"c\"},2,FALSE)").unwrap(),
            FormulaValue::String("b".into())
        );
    }

    #[test]
    fn test_abs_function() {
        // Basic positive/negative
        assert_eq!(eval("=ABS(-5)").unwrap(), FormulaValue::Number(5.0));
        assert_eq!(eval("=ABS(5)").unwrap(), FormulaValue::Number(5.0));
        assert_eq!(eval("=ABS(0)").unwrap(), FormulaValue::Number(0.0));
        // Decimal values
        assert_eq!(eval("=ABS(-3.14)").unwrap(), FormulaValue::Number(3.14));
        // Nested in expression
        assert_eq!(eval("=ABS(-2)+ABS(-3)").unwrap(), FormulaValue::Number(5.0));
    }

    #[test]
    fn test_round_function() {
        // Basic rounding
        assert_eq!(eval("=ROUND(2.5, 0)").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=ROUND(2.4, 0)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(eval("=ROUND(2.49, 0)").unwrap(), FormulaValue::Number(2.0));
        // Negative numbers - round half away from zero
        assert_eq!(eval("=ROUND(-2.5, 0)").unwrap(), FormulaValue::Number(-3.0));
        assert_eq!(eval("=ROUND(-2.4, 0)").unwrap(), FormulaValue::Number(-2.0));
        // Decimal places
        assert_eq!(
            eval("=ROUND(3.14159, 2)").unwrap(),
            FormulaValue::Number(3.14)
        );
        assert_eq!(
            eval("=ROUND(3.145, 2)").unwrap(),
            FormulaValue::Number(3.15)
        );
        // Negative digits (round to left of decimal)
        assert_eq!(
            eval("=ROUND(1234.5, -2)").unwrap(),
            FormulaValue::Number(1200.0)
        );
        assert_eq!(
            eval("=ROUND(1250, -2)").unwrap(),
            FormulaValue::Number(1300.0)
        );
        assert_eq!(
            eval("=ROUND(1249, -2)").unwrap(),
            FormulaValue::Number(1200.0)
        );
        // Default to 0 digits
        assert_eq!(eval("=ROUND(2.5)").unwrap(), FormulaValue::Number(3.0));
    }

    #[test]
    fn test_mod_function() {
        // Basic positive cases
        assert_eq!(eval("=MOD(3, 2)").unwrap(), FormulaValue::Number(1.0));
        assert_eq!(eval("=MOD(10, 3)").unwrap(), FormulaValue::Number(1.0));
        assert_eq!(eval("=MOD(6, 3)").unwrap(), FormulaValue::Number(0.0));
        // Negative dividend - result same sign as divisor (Excel behavior)
        assert_eq!(eval("=MOD(-3, 2)").unwrap(), FormulaValue::Number(1.0));
        // Negative divisor - result same sign as divisor
        assert_eq!(eval("=MOD(3, -2)").unwrap(), FormulaValue::Number(-1.0));
        assert_eq!(eval("=MOD(-3, -2)").unwrap(), FormulaValue::Number(-1.0));
        // Division by zero
        assert_eq!(
            eval("=MOD(5, 0)").unwrap(),
            FormulaValue::Error(CellError::Div0)
        );
    }

    #[test]
    fn test_iferror_function() {
        // Error cases - should return second argument
        assert_eq!(eval("=IFERROR(1/0, 0)").unwrap(), FormulaValue::Number(0.0));
        assert_eq!(
            eval("=IFERROR(1/0, \"Error\")").unwrap(),
            FormulaValue::String("Error".into())
        );
        // Non-error cases - should return first argument
        assert_eq!(eval("=IFERROR(5, 0)").unwrap(), FormulaValue::Number(5.0));
        assert_eq!(
            eval("=IFERROR(\"ok\", 0)").unwrap(),
            FormulaValue::String("ok".into())
        );
        // NA error
        assert_eq!(
            eval("=IFERROR(NA(), 999)").unwrap(),
            FormulaValue::Number(999.0)
        );
    }

    #[test]
    fn test_ifna_function() {
        // NA error - should return second argument
        assert_eq!(
            eval("=IFNA(NA(), 999)").unwrap(),
            FormulaValue::Number(999.0)
        );
        // Other errors - should propagate (not caught by IFNA)
        assert_eq!(
            eval("=IFNA(1/0, 0)").unwrap(),
            FormulaValue::Error(CellError::Div0)
        );
        // Non-error - should return first argument
        assert_eq!(eval("=IFNA(5, 0)").unwrap(), FormulaValue::Number(5.0));
    }

    #[test]
    fn test_counta_function() {
        // Array with mixed values
        // Note: {1, "a", TRUE} has 3 non-empty values
        assert_eq!(eval("=COUNTA({1,2,3})").unwrap(), FormulaValue::Number(3.0));
        // Single values
        assert_eq!(eval("=COUNTA(5)").unwrap(), FormulaValue::Number(1.0));
        assert_eq!(
            eval("=COUNTA(\"hello\")").unwrap(),
            FormulaValue::Number(1.0)
        );
        assert_eq!(eval("=COUNTA(TRUE)").unwrap(), FormulaValue::Number(1.0));
        // Multiple arguments
        assert_eq!(eval("=COUNTA(1, 2, 3)").unwrap(), FormulaValue::Number(3.0));
    }

    #[test]
    fn test_countblank_function() {
        // For now just test with non-blank single values
        assert_eq!(eval("=COUNTBLANK(5)").unwrap(), FormulaValue::Number(0.0));
        // Empty string counts as blank
        assert_eq!(
            eval("=COUNTBLANK(\"\")").unwrap(),
            FormulaValue::Number(1.0)
        );
    }

    #[test]
    fn test_int_function() {
        // Positive numbers
        assert_eq!(eval("=INT(3.7)").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=INT(3.2)").unwrap(), FormulaValue::Number(3.0));
        // Negative numbers - floors toward negative infinity
        assert_eq!(eval("=INT(-3.7)").unwrap(), FormulaValue::Number(-4.0));
        assert_eq!(eval("=INT(-3.2)").unwrap(), FormulaValue::Number(-4.0));
        // Integers unchanged
        assert_eq!(eval("=INT(5)").unwrap(), FormulaValue::Number(5.0));
    }

    #[test]
    fn test_trunc_function() {
        // Positive numbers - truncates toward zero
        assert_eq!(eval("=TRUNC(3.7)").unwrap(), FormulaValue::Number(3.0));
        // Negative numbers - truncates toward zero (not floor!)
        assert_eq!(eval("=TRUNC(-3.7)").unwrap(), FormulaValue::Number(-3.0));
        // With decimal places
        assert_eq!(
            eval("=TRUNC(3.14159, 2)").unwrap(),
            FormulaValue::Number(3.14)
        );
        // Negative decimal places
        assert_eq!(
            eval("=TRUNC(1234, -2)").unwrap(),
            FormulaValue::Number(1200.0)
        );
    }

    #[test]
    fn test_trig_functions() {
        // SIN
        assert_eq!(eval("=SIN(0)").unwrap(), FormulaValue::Number(0.0));
        assert_approx(eval("=SIN(PI()/2)").unwrap(), 1.0);
        assert_approx(eval("=SIN(PI())").unwrap(), 0.0);

        // COS
        assert_eq!(eval("=COS(0)").unwrap(), FormulaValue::Number(1.0));
        assert_approx(eval("=COS(PI()/2)").unwrap(), 0.0);
        assert_approx(eval("=COS(PI())").unwrap(), -1.0);

        // TAN
        assert_eq!(eval("=TAN(0)").unwrap(), FormulaValue::Number(0.0));
        assert_approx(eval("=TAN(PI()/4)").unwrap(), 1.0);

        // ASIN
        assert_eq!(eval("=ASIN(0)").unwrap(), FormulaValue::Number(0.0));
        assert_approx(eval("=ASIN(1)").unwrap(), std::f64::consts::FRAC_PI_2);
        // Out of range
        assert_eq!(
            eval("=ASIN(2)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );

        // ACOS
        assert_eq!(eval("=ACOS(1)").unwrap(), FormulaValue::Number(0.0));
        assert_approx(eval("=ACOS(0)").unwrap(), std::f64::consts::FRAC_PI_2);
        // Out of range
        assert_eq!(
            eval("=ACOS(2)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );

        // ATAN
        assert_eq!(eval("=ATAN(0)").unwrap(), FormulaValue::Number(0.0));
        assert_approx(eval("=ATAN(1)").unwrap(), std::f64::consts::FRAC_PI_4);

        // ATAN2
        assert_approx(eval("=ATAN2(1,1)").unwrap(), std::f64::consts::FRAC_PI_4);
        assert_approx(eval("=ATAN2(1,0)").unwrap(), 0.0);
        assert_approx(eval("=ATAN2(0,1)").unwrap(), std::f64::consts::FRAC_PI_2);
        // Both zero
        assert_eq!(
            eval("=ATAN2(0,0)").unwrap(),
            FormulaValue::Error(CellError::Div0)
        );

        // DEGREES
        assert_approx(eval("=DEGREES(PI())").unwrap(), 180.0);
        assert_approx(eval("=DEGREES(PI()/2)").unwrap(), 90.0);

        // RADIANS
        assert_approx(eval("=RADIANS(180)").unwrap(), std::f64::consts::PI);
        assert_approx(eval("=RADIANS(90)").unwrap(), std::f64::consts::FRAC_PI_2);
    }

    #[test]
    fn test_logical_true_false_xor() {
        // TRUE and FALSE
        assert_eq!(eval("=TRUE()").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=FALSE()").unwrap(), FormulaValue::Boolean(false));

        // XOR - true if odd number of TRUE values
        assert_eq!(eval("=XOR(TRUE)").unwrap(), FormulaValue::Boolean(true));
        assert_eq!(eval("=XOR(FALSE)").unwrap(), FormulaValue::Boolean(false));
        assert_eq!(
            eval("=XOR(TRUE, TRUE)").unwrap(),
            FormulaValue::Boolean(false)
        );
        assert_eq!(
            eval("=XOR(TRUE, FALSE)").unwrap(),
            FormulaValue::Boolean(true)
        );
        assert_eq!(
            eval("=XOR(TRUE, TRUE, TRUE)").unwrap(),
            FormulaValue::Boolean(true)
        );
        assert_eq!(eval("=XOR(1, 0, 1)").unwrap(), FormulaValue::Boolean(false));
    }

    #[test]
    fn test_char_code_functions() {
        // CHAR - convert number to character
        assert_eq!(eval("=CHAR(65)").unwrap(), FormulaValue::String("A".into()));
        assert_eq!(eval("=CHAR(97)").unwrap(), FormulaValue::String("a".into()));
        assert_eq!(eval("=CHAR(49)").unwrap(), FormulaValue::String("1".into()));

        // CODE - convert character to number
        assert_eq!(eval("=CODE(\"A\")").unwrap(), FormulaValue::Number(65.0));
        assert_eq!(eval("=CODE(\"a\")").unwrap(), FormulaValue::Number(97.0));
        assert_eq!(eval("=CODE(\"ABC\")").unwrap(), FormulaValue::Number(65.0)); // First char only

        // Round trip
        assert_eq!(
            eval("=CHAR(CODE(\"Z\"))").unwrap(),
            FormulaValue::String("Z".into())
        );
    }

    #[test]
    fn test_clean_value_functions() {
        // CLEAN - removes non-printable characters
        assert_eq!(
            eval("=CLEAN(\"Hello\")").unwrap(),
            FormulaValue::String("Hello".into())
        );

        // VALUE - convert text to number
        assert_eq!(
            eval("=VALUE(\"123\")").unwrap(),
            FormulaValue::Number(123.0)
        );
        assert_eq!(
            eval("=VALUE(\"3.14\")").unwrap(),
            FormulaValue::Number(3.14)
        );
        assert_eq!(
            eval("=VALUE(\"abc\")").unwrap(),
            FormulaValue::Error(CellError::Value)
        );

        // T - returns text, empty for non-text
        assert_eq!(
            eval("=T(\"Hello\")").unwrap(),
            FormulaValue::String("Hello".into())
        );
        assert_eq!(eval("=T(123)").unwrap(), FormulaValue::String("".into()));

        // N - returns number, 0 for non-number
        assert_eq!(eval("=N(123)").unwrap(), FormulaValue::Number(123.0));
        assert_eq!(eval("=N(TRUE)").unwrap(), FormulaValue::Number(1.0));
        assert_eq!(eval("=N(\"text\")").unwrap(), FormulaValue::Number(0.0));
    }

    #[test]
    fn test_rounding_functions() {
        // ROUNDUP - away from zero
        assert_eq!(eval("=ROUNDUP(3.2, 0)").unwrap(), FormulaValue::Number(4.0));
        assert_eq!(eval("=ROUNDUP(3.7, 0)").unwrap(), FormulaValue::Number(4.0));
        assert_eq!(
            eval("=ROUNDUP(-3.2, 0)").unwrap(),
            FormulaValue::Number(-4.0)
        );
        assert_eq!(
            eval("=ROUNDUP(3.14159, 2)").unwrap(),
            FormulaValue::Number(3.15)
        );

        // ROUNDDOWN - toward zero
        assert_eq!(
            eval("=ROUNDDOWN(3.9, 0)").unwrap(),
            FormulaValue::Number(3.0)
        );
        assert_eq!(
            eval("=ROUNDDOWN(-3.9, 0)").unwrap(),
            FormulaValue::Number(-3.0)
        );
        assert_eq!(
            eval("=ROUNDDOWN(3.14159, 2)").unwrap(),
            FormulaValue::Number(3.14)
        );

        // CEILING.MATH
        assert_eq!(
            eval("=CEILING.MATH(4.3)").unwrap(),
            FormulaValue::Number(5.0)
        );
        assert_eq!(
            eval("=CEILING.MATH(-4.3)").unwrap(),
            FormulaValue::Number(-4.0)
        );
        assert_eq!(
            eval("=CEILING.MATH(6.7, 2)").unwrap(),
            FormulaValue::Number(8.0)
        );

        // FLOOR.MATH
        assert_eq!(eval("=FLOOR.MATH(4.7)").unwrap(), FormulaValue::Number(4.0));
        assert_eq!(
            eval("=FLOOR.MATH(-4.7)").unwrap(),
            FormulaValue::Number(-5.0)
        );
        assert_eq!(
            eval("=FLOOR.MATH(7.3, 2)").unwrap(),
            FormulaValue::Number(6.0)
        );

        // ODD - round to nearest odd integer away from zero
        assert_eq!(eval("=ODD(1.5)").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=ODD(2)").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=ODD(3)").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=ODD(-1.5)").unwrap(), FormulaValue::Number(-3.0));

        // EVEN - round to nearest even integer away from zero
        assert_eq!(eval("=EVEN(1.5)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(eval("=EVEN(2)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(eval("=EVEN(3)").unwrap(), FormulaValue::Number(4.0));
        assert_eq!(eval("=EVEN(-1.5)").unwrap(), FormulaValue::Number(-2.0));
    }

    #[test]
    fn test_sqrt_function() {
        assert_eq!(eval("=SQRT(4)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(eval("=SQRT(9)").unwrap(), FormulaValue::Number(3.0));
        assert_eq!(eval("=SQRT(0)").unwrap(), FormulaValue::Number(0.0));
        // Negative numbers return error
        assert_eq!(
            eval("=SQRT(-1)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );
    }

    #[test]
    fn test_power_function() {
        assert_eq!(eval("=POWER(2, 3)").unwrap(), FormulaValue::Number(8.0));
        assert_eq!(eval("=POWER(10, 2)").unwrap(), FormulaValue::Number(100.0));
        assert_eq!(eval("=POWER(4, 0.5)").unwrap(), FormulaValue::Number(2.0)); // Square root
        assert_eq!(eval("=POWER(2, -1)").unwrap(), FormulaValue::Number(0.5));
    }

    // Helper for approximate floating point comparison in tests
    fn assert_approx(result: FormulaValue, expected: f64) {
        if let FormulaValue::Number(n) = result {
            assert!(
                (n - expected).abs() < 1e-9,
                "Expected {} but got {}",
                expected,
                n
            );
        } else {
            panic!("Expected Number but got {:?}", result);
        }
    }

    #[test]
    fn test_log_functions() {
        // LOG with default base 10
        assert_approx(eval("=LOG(100)").unwrap(), 2.0);
        assert_approx(eval("=LOG(1000)").unwrap(), 3.0);
        // LOG with custom base
        assert_approx(eval("=LOG(8, 2)").unwrap(), 3.0);
        // LOG10
        assert_approx(eval("=LOG10(100)").unwrap(), 2.0);
        // LN (natural log) - use actual e for precise test
        assert_approx(eval("=LN(EXP(1))").unwrap(), 1.0);
        // Negative inputs return error
        assert_eq!(
            eval("=LOG(-1)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );
    }

    #[test]
    fn test_exp_function() {
        assert_eq!(eval("=EXP(0)").unwrap(), FormulaValue::Number(1.0));
        let exp1 = eval("=EXP(1)").unwrap();
        if let FormulaValue::Number(n) = exp1 {
            assert!((n - std::f64::consts::E).abs() < 0.0001);
        }
    }

    #[test]
    fn test_pi_function() {
        let pi = eval("=PI()").unwrap();
        if let FormulaValue::Number(n) = pi {
            assert!((n - std::f64::consts::PI).abs() < 0.0000001);
        }
    }

    #[test]
    fn test_find_function() {
        // Basic find
        assert_eq!(
            eval("=FIND(\"o\", \"Hello\")").unwrap(),
            FormulaValue::Number(5.0)
        );
        assert_eq!(
            eval("=FIND(\"l\", \"Hello\")").unwrap(),
            FormulaValue::Number(3.0)
        );
        // Case-sensitive
        assert_eq!(
            eval("=FIND(\"H\", \"Hello\")").unwrap(),
            FormulaValue::Number(1.0)
        );
        assert_eq!(
            eval("=FIND(\"h\", \"Hello\")").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
        // With start position
        assert_eq!(
            eval("=FIND(\"l\", \"Hello\", 4)").unwrap(),
            FormulaValue::Number(4.0)
        );
        // Not found
        assert_eq!(
            eval("=FIND(\"z\", \"Hello\")").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
    }

    #[test]
    fn test_search_function() {
        // Basic search (case-insensitive)
        assert_eq!(
            eval("=SEARCH(\"o\", \"Hello\")").unwrap(),
            FormulaValue::Number(5.0)
        );
        assert_eq!(
            eval("=SEARCH(\"H\", \"Hello\")").unwrap(),
            FormulaValue::Number(1.0)
        );
        assert_eq!(
            eval("=SEARCH(\"h\", \"Hello\")").unwrap(),
            FormulaValue::Number(1.0)
        ); // Case insensitive!
           // With start position
        assert_eq!(
            eval("=SEARCH(\"l\", \"Hello\", 4)").unwrap(),
            FormulaValue::Number(4.0)
        );
    }

    #[test]
    fn test_exact_function() {
        assert_eq!(
            eval("=EXACT(\"Hello\", \"Hello\")").unwrap(),
            FormulaValue::Boolean(true)
        );
        assert_eq!(
            eval("=EXACT(\"Hello\", \"hello\")").unwrap(),
            FormulaValue::Boolean(false)
        ); // Case sensitive
        assert_eq!(
            eval("=EXACT(\"abc\", \"abc\")").unwrap(),
            FormulaValue::Boolean(true)
        );
    }

    #[test]
    fn test_rept_function() {
        assert_eq!(
            eval("=REPT(\"ab\", 3)").unwrap(),
            FormulaValue::String("ababab".into())
        );
        assert_eq!(
            eval("=REPT(\"x\", 5)").unwrap(),
            FormulaValue::String("xxxxx".into())
        );
        assert_eq!(
            eval("=REPT(\"test\", 0)").unwrap(),
            FormulaValue::String("".into())
        );
    }

    #[test]
    fn test_substitute_function() {
        // Replace all occurrences
        assert_eq!(
            eval("=SUBSTITUTE(\"Hello World\", \"o\", \"0\")").unwrap(),
            FormulaValue::String("Hell0 W0rld".into())
        );
        // Replace specific occurrence
        assert_eq!(
            eval("=SUBSTITUTE(\"Hello World\", \"o\", \"0\", 1)").unwrap(),
            FormulaValue::String("Hell0 World".into())
        );
        assert_eq!(
            eval("=SUBSTITUTE(\"Hello World\", \"o\", \"0\", 2)").unwrap(),
            FormulaValue::String("Hello W0rld".into())
        );
    }

    #[test]
    fn test_proper_function() {
        assert_eq!(
            eval("=PROPER(\"hello world\")").unwrap(),
            FormulaValue::String("Hello World".into())
        );
        assert_eq!(
            eval("=PROPER(\"HELLO WORLD\")").unwrap(),
            FormulaValue::String("Hello World".into())
        );
        assert_eq!(
            eval("=PROPER(\"hELLO wORLD\")").unwrap(),
            FormulaValue::String("Hello World".into())
        );
    }

    #[test]
    fn test_sumif_function() {
        // Basic numeric criteria - sum values equal to 5
        assert_eq!(
            eval("=SUMIF({1,5,3,5,2}, 5)").unwrap(),
            FormulaValue::Number(10.0) // 5 + 5
        );

        // Greater than criteria
        assert_eq!(
            eval("=SUMIF({1,5,3,8,2}, \">3\")").unwrap(),
            FormulaValue::Number(13.0) // 5 + 8
        );

        // Greater than or equal
        assert_eq!(
            eval("=SUMIF({1,5,3,8,2}, \">=3\")").unwrap(),
            FormulaValue::Number(16.0) // 5 + 3 + 8
        );

        // Less than
        assert_eq!(
            eval("=SUMIF({1,5,3,8,2}, \"<3\")").unwrap(),
            FormulaValue::Number(3.0) // 1 + 2
        );

        // Not equal
        assert_eq!(
            eval("=SUMIF({1,5,3,5,2}, \"<>5\")").unwrap(),
            FormulaValue::Number(6.0) // 1 + 3 + 2
        );

        // With separate sum_range (2D arrays for range and sum)
        // Range: check column 1, sum from column 2
        assert_eq!(
            eval("=SUMIF({1;5;3}, 5, {10;20;30})").unwrap(),
            FormulaValue::Number(20.0) // Row 2 matches, sum 20
        );

        // Multiple matches with sum_range
        assert_eq!(
            eval("=SUMIF({1;5;5}, 5, {10;20;30})").unwrap(),
            FormulaValue::Number(50.0) // Rows 2,3 match, sum 20+30
        );

        // String criteria as number
        assert_eq!(
            eval("=SUMIF({1,5,3}, \"5\")").unwrap(),
            FormulaValue::Number(5.0)
        );

        // Zero sum when nothing matches
        assert_eq!(
            eval("=SUMIF({1,2,3}, 99)").unwrap(),
            FormulaValue::Number(0.0)
        );
    }

    #[test]
    fn test_countif_function() {
        // Count values equal to 5
        assert_eq!(
            eval("=COUNTIF({1,5,3,5,2}, 5)").unwrap(),
            FormulaValue::Number(2.0)
        );

        // Count values greater than 3
        assert_eq!(
            eval("=COUNTIF({1,5,3,8,2}, \">3\")").unwrap(),
            FormulaValue::Number(2.0) // 5, 8
        );

        // Count values greater than or equal to 3
        assert_eq!(
            eval("=COUNTIF({1,5,3,8,2}, \">=3\")").unwrap(),
            FormulaValue::Number(3.0) // 5, 3, 8
        );

        // Count values less than 3
        assert_eq!(
            eval("=COUNTIF({1,5,3,8,2}, \"<3\")").unwrap(),
            FormulaValue::Number(2.0) // 1, 2
        );

        // Count values not equal to 5
        assert_eq!(
            eval("=COUNTIF({1,5,3,5,2}, \"<>5\")").unwrap(),
            FormulaValue::Number(3.0) // 1, 3, 2
        );

        // No matches
        assert_eq!(
            eval("=COUNTIF({1,2,3}, 99)").unwrap(),
            FormulaValue::Number(0.0)
        );

        // String criteria as number
        assert_eq!(
            eval("=COUNTIF({1,5,3}, \"5\")").unwrap(),
            FormulaValue::Number(1.0)
        );
    }

    #[test]
    fn test_averageif_function() {
        // Average of values equal to 5
        assert_eq!(
            eval("=AVERAGEIF({5,5,5}, 5)").unwrap(),
            FormulaValue::Number(5.0)
        );

        // Average of values greater than 3
        assert_eq!(
            eval("=AVERAGEIF({1,5,3,7,2}, \">3\")").unwrap(),
            FormulaValue::Number(6.0) // (5 + 7) / 2
        );

        // With separate average_range
        // Range: check column, average from different column
        assert_eq!(
            eval("=AVERAGEIF({1;5;3}, 5, {10;20;30})").unwrap(),
            FormulaValue::Number(20.0) // Row 2 matches, avg = 20
        );

        // Multiple matches with average_range
        assert_eq!(
            eval("=AVERAGEIF({5;5;3}, 5, {10;20;30})").unwrap(),
            FormulaValue::Number(15.0) // Rows 1,2 match, avg = (10+20)/2
        );

        // No matches - returns #DIV/0!
        assert_eq!(
            eval("=AVERAGEIF({1,2,3}, 99)").unwrap(),
            FormulaValue::Error(CellError::Div0)
        );
    }

    #[test]
    fn test_median_function() {
        // Odd count - middle value
        assert_eq!(eval("=MEDIAN(1, 2, 3)").unwrap(), FormulaValue::Number(2.0));
        assert_eq!(
            eval("=MEDIAN(1, 5, 3, 9, 7)").unwrap(),
            FormulaValue::Number(5.0)
        );

        // Even count - average of two middle values
        assert_eq!(
            eval("=MEDIAN(1, 2, 3, 4)").unwrap(),
            FormulaValue::Number(2.5)
        );
        assert_eq!(
            eval("=MEDIAN(1, 2, 3, 4, 5, 6)").unwrap(),
            FormulaValue::Number(3.5)
        );

        // With array
        assert_eq!(
            eval("=MEDIAN({1, 5, 3, 9, 7})").unwrap(),
            FormulaValue::Number(5.0)
        );

        // Single value
        assert_eq!(eval("=MEDIAN(42)").unwrap(), FormulaValue::Number(42.0));
    }

    #[test]
    fn test_large_function() {
        // K-th largest value
        assert_eq!(
            eval("=LARGE({1,5,3,8,2}, 1)").unwrap(),
            FormulaValue::Number(8.0) // Largest
        );
        assert_eq!(
            eval("=LARGE({1,5,3,8,2}, 2)").unwrap(),
            FormulaValue::Number(5.0) // 2nd largest
        );
        assert_eq!(
            eval("=LARGE({1,5,3,8,2}, 5)").unwrap(),
            FormulaValue::Number(1.0) // 5th largest (smallest)
        );

        // K out of range
        assert_eq!(
            eval("=LARGE({1,2,3}, 0)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );
        assert_eq!(
            eval("=LARGE({1,2,3}, 4)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );
    }

    #[test]
    fn test_small_function() {
        // K-th smallest value
        assert_eq!(
            eval("=SMALL({1,5,3,8,2}, 1)").unwrap(),
            FormulaValue::Number(1.0) // Smallest
        );
        assert_eq!(
            eval("=SMALL({1,5,3,8,2}, 2)").unwrap(),
            FormulaValue::Number(2.0) // 2nd smallest
        );
        assert_eq!(
            eval("=SMALL({1,5,3,8,2}, 5)").unwrap(),
            FormulaValue::Number(8.0) // 5th smallest (largest)
        );

        // K out of range
        assert_eq!(
            eval("=SMALL({1,2,3}, 0)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );
        assert_eq!(
            eval("=SMALL({1,2,3}, 4)").unwrap(),
            FormulaValue::Error(CellError::Num)
        );
    }

    #[test]
    fn test_rows_columns_functions() {
        // ROWS - count rows in array
        assert_eq!(
            eval("=ROWS({1,2,3})").unwrap(),
            FormulaValue::Number(1.0) // 1 row, 3 columns
        );
        assert_eq!(
            eval("=ROWS({1;2;3})").unwrap(),
            FormulaValue::Number(3.0) // 3 rows, 1 column
        );
        assert_eq!(
            eval("=ROWS({1,2;3,4;5,6})").unwrap(),
            FormulaValue::Number(3.0) // 3 rows
        );
        // Single value = 1 row
        assert_eq!(eval("=ROWS(5)").unwrap(), FormulaValue::Number(1.0));

        // COLUMNS - count columns in array
        assert_eq!(
            eval("=COLUMNS({1,2,3})").unwrap(),
            FormulaValue::Number(3.0) // 1 row, 3 columns
        );
        assert_eq!(
            eval("=COLUMNS({1;2;3})").unwrap(),
            FormulaValue::Number(1.0) // 3 rows, 1 column
        );
        assert_eq!(
            eval("=COLUMNS({1,2;3,4;5,6})").unwrap(),
            FormulaValue::Number(2.0) // 2 columns
        );
        // Single value = 1 column
        assert_eq!(eval("=COLUMNS(5)").unwrap(), FormulaValue::Number(1.0));
    }

    #[test]
    fn test_row_column_functions() {
        // ROW() with no args - returns current row (default context is row 0, so 1-indexed = 1)
        assert_eq!(eval("=ROW()").unwrap(), FormulaValue::Number(1.0));

        // COLUMN() with no args - returns current column (default context is col 0, so 1-indexed = 1)
        assert_eq!(eval("=COLUMN()").unwrap(), FormulaValue::Number(1.0));

        // ROW with single value - returns current row context
        assert_eq!(eval("=ROW(5)").unwrap(), FormulaValue::Number(1.0));

        // COLUMN with single value - returns current column context
        assert_eq!(eval("=COLUMN(5)").unwrap(), FormulaValue::Number(1.0));

        // ROW with array - returns column vector of row numbers
        // For {1;2;3} (3 rows), returns {1;2;3} since default current_row=0 -> 1,2,3
        let result = eval("=ROW({1;2;3})").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                assert_eq!(arr.len(), 3); // 3 rows
                assert_eq!(arr[0].len(), 1); // 1 column each
                assert_eq!(arr[0][0], FormulaValue::Number(1.0));
                assert_eq!(arr[1][0], FormulaValue::Number(2.0));
                assert_eq!(arr[2][0], FormulaValue::Number(3.0));
            }
            _ => panic!("Expected array result"),
        }

        // COLUMN with array - returns row vector of column numbers
        // For {1,2,3} (3 columns), returns {1,2,3}
        let result = eval("=COLUMN({1,2,3})").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                assert_eq!(arr.len(), 1); // 1 row
                assert_eq!(arr[0].len(), 3); // 3 columns
                assert_eq!(arr[0][0], FormulaValue::Number(1.0));
                assert_eq!(arr[0][1], FormulaValue::Number(2.0));
                assert_eq!(arr[0][2], FormulaValue::Number(3.0));
            }
            _ => panic!("Expected array result"),
        }
    }

    #[test]
    fn test_choose_function() {
        // Basic selection
        assert_eq!(
            eval("=CHOOSE(1, \"a\", \"b\", \"c\")").unwrap(),
            FormulaValue::String("a".into())
        );
        assert_eq!(
            eval("=CHOOSE(2, \"a\", \"b\", \"c\")").unwrap(),
            FormulaValue::String("b".into())
        );
        assert_eq!(
            eval("=CHOOSE(3, \"a\", \"b\", \"c\")").unwrap(),
            FormulaValue::String("c".into())
        );

        // With numbers
        assert_eq!(
            eval("=CHOOSE(2, 10, 20, 30)").unwrap(),
            FormulaValue::Number(20.0)
        );

        // Index floored
        assert_eq!(
            eval("=CHOOSE(2.9, 10, 20, 30)").unwrap(),
            FormulaValue::Number(20.0) // 2.9 -> 2
        );

        // Out of range
        assert_eq!(
            eval("=CHOOSE(0, \"a\", \"b\")").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
        assert_eq!(
            eval("=CHOOSE(4, \"a\", \"b\", \"c\")").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
    }

    #[test]
    fn test_ifs_function() {
        // First TRUE wins
        assert_eq!(
            eval("=IFS(FALSE, 1, TRUE, 2, TRUE, 3)").unwrap(),
            FormulaValue::Number(2.0)
        );

        // First condition TRUE
        assert_eq!(
            eval("=IFS(TRUE, \"yes\", FALSE, \"no\")").unwrap(),
            FormulaValue::String("yes".into())
        );

        // No TRUE condition = #N/A
        assert_eq!(
            eval("=IFS(FALSE, 1, FALSE, 2)").unwrap(),
            FormulaValue::Error(CellError::Na)
        );

        // Numeric conditions (0 = false, non-zero = true)
        assert_eq!(
            eval("=IFS(0, \"zero\", 1, \"one\")").unwrap(),
            FormulaValue::String("one".into())
        );
    }

    #[test]
    fn test_switch_function() {
        // Basic matching
        assert_eq!(
            eval("=SWITCH(2, 1, \"one\", 2, \"two\", 3, \"three\")").unwrap(),
            FormulaValue::String("two".into())
        );

        // With default (odd args after expression)
        assert_eq!(
            eval("=SWITCH(99, 1, \"one\", 2, \"two\", \"default\")").unwrap(),
            FormulaValue::String("default".into())
        );

        // No match, no default = #N/A
        assert_eq!(
            eval("=SWITCH(99, 1, \"one\", 2, \"two\")").unwrap(),
            FormulaValue::Error(CellError::Na)
        );

        // String matching (case insensitive)
        assert_eq!(
            eval("=SWITCH(\"B\", \"a\", 1, \"b\", 2, \"c\", 3)").unwrap(),
            FormulaValue::Number(2.0)
        );

        // First match wins
        assert_eq!(
            eval("=SWITCH(1, 1, \"first\", 1, \"second\")").unwrap(),
            FormulaValue::String("first".into())
        );
    }

    #[test]
    fn test_sumproduct_function() {
        // Basic: multiply corresponding elements and sum
        // {1,2,3} * {4,5,6} = {4,10,18} -> sum = 32
        assert_eq!(
            eval("=SUMPRODUCT({1,2,3}, {4,5,6})").unwrap(),
            FormulaValue::Number(32.0)
        );

        // Single array: just sum
        assert_eq!(
            eval("=SUMPRODUCT({1,2,3,4})").unwrap(),
            FormulaValue::Number(10.0)
        );

        // 2D array
        // {1,2;3,4} * {5,6;7,8} = {5,12;21,32} -> sum = 70
        assert_eq!(
            eval("=SUMPRODUCT({1,2;3,4}, {5,6;7,8})").unwrap(),
            FormulaValue::Number(70.0)
        );

        // Three arrays
        // {1,2} * {3,4} * {5,6} = {15,48} -> sum = 63
        assert_eq!(
            eval("=SUMPRODUCT({1,2}, {3,4}, {5,6})").unwrap(),
            FormulaValue::Number(63.0)
        );

        // Mismatched dimensions = #VALUE!
        assert_eq!(
            eval("=SUMPRODUCT({1,2,3}, {4,5})").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
    }

    #[test]
    fn test_sumifs_function() {
        // SUMIFS(sum_range, criteria_range1, criteria1, ...)
        // Sum where criteria matches
        // Sum {10,20,30,40} where {1,2,1,2} = 1 -> 10+30 = 40
        assert_eq!(
            eval("=SUMIFS({10,20,30,40}, {1,2,1,2}, 1)").unwrap(),
            FormulaValue::Number(40.0)
        );

        // Sum where value > 15: {10,20,30,40} where {10,20,30,40} > 15 -> 20+30+40 = 90
        assert_eq!(
            eval("=SUMIFS({10,20,30,40}, {10,20,30,40}, \">15\")").unwrap(),
            FormulaValue::Number(90.0)
        );

        // Multiple criteria: sum where A=1 AND B>2
        // {10,20,30,40} where {1,1,2,1}=1 AND {1,3,5,4}>2 -> 20+40 = 60
        assert_eq!(
            eval("=SUMIFS({10,20,30,40}, {1,1,2,1}, 1, {1,3,5,4}, \">2\")").unwrap(),
            FormulaValue::Number(60.0)
        );
    }

    #[test]
    fn test_countifs_function() {
        // COUNTIFS(criteria_range1, criteria1, ...)
        // Count where value = 1
        assert_eq!(
            eval("=COUNTIFS({1,2,1,2,1}, 1)").unwrap(),
            FormulaValue::Number(3.0)
        );

        // Count where value > 2
        assert_eq!(
            eval("=COUNTIFS({1,2,3,4,5}, \">2\")").unwrap(),
            FormulaValue::Number(3.0) // 3, 4, 5
        );

        // Multiple criteria: count where A=1 AND B>2
        assert_eq!(
            eval("=COUNTIFS({1,1,2,1}, 1, {1,3,5,4}, \">2\")").unwrap(),
            FormulaValue::Number(2.0) // positions 2 and 4
        );
    }

    #[test]
    fn test_averageifs_function() {
        // AVERAGEIFS(avg_range, criteria_range1, criteria1, ...)
        // Average where criteria matches
        // Average {10,20,30,40} where {1,2,1,2} = 1 -> (10+30)/2 = 20
        assert_eq!(
            eval("=AVERAGEIFS({10,20,30,40}, {1,2,1,2}, 1)").unwrap(),
            FormulaValue::Number(20.0)
        );

        // No matches = #DIV/0!
        assert_eq!(
            eval("=AVERAGEIFS({10,20,30}, {1,2,3}, 99)").unwrap(),
            FormulaValue::Error(CellError::Div0)
        );

        // Multiple criteria: sum where A=1 AND B>2
        // {10,20,30,40} where {1,1,2,1}=1 AND {5,3,5,4}>2
        // Index 0: 1=1 ✓ AND 5>2 ✓ -> 10
        // Index 1: 1=1 ✓ AND 3>2 ✓ -> 20
        // Index 2: 2=1 ✗ -> excluded
        // Index 3: 1=1 ✓ AND 4>2 ✓ -> 40
        // Average of {10,20,40} = 70/3 ≈ 23.33
        let result = eval("=AVERAGEIFS({10,20,30,40}, {1,1,2,1}, 1, {5,3,5,4}, \">2\")").unwrap();
        if let FormulaValue::Number(n) = result {
            assert!((n - 23.333333333333332).abs() < 1e-10);
        } else {
            panic!("Expected Number");
        }
    }

    #[test]
    fn test_named_ranges() {
        // Test named range resolution
        use duke_sheets_core::Workbook;

        let mut workbook = Workbook::new();

        // Set up some cell values
        {
            let sheet = workbook.worksheet_mut(0).unwrap();
            sheet
                .set_cell_value_at(0, 0, duke_sheets_core::CellValue::Number(100.0))
                .unwrap(); // A1
            sheet
                .set_cell_value_at(0, 1, duke_sheets_core::CellValue::Number(200.0))
                .unwrap(); // B1
            sheet
                .set_cell_value_at(1, 0, duke_sheets_core::CellValue::Number(10.0))
                .unwrap(); // A2
            sheet
                .set_cell_value_at(1, 1, duke_sheets_core::CellValue::Number(20.0))
                .unwrap(); // B2
        }

        // Define named ranges
        workbook.define_name("Price", "Sheet1!$A$1").unwrap();
        workbook.define_name("TaxRate", "0.05").unwrap(); // Constant
        workbook
            .define_name("DataRange", "Sheet1!$A$1:$B$2")
            .unwrap();

        // Create evaluation context with the workbook
        let ctx = EvaluationContext::new(Some(&workbook), 0, 0, 0);

        // Test resolving a cell reference
        let result = ctx.resolve_named_range("Price").unwrap();
        assert_eq!(result, FormulaValue::Number(100.0));

        // Test resolving a constant
        let result = ctx.resolve_named_range("TaxRate").unwrap();
        assert_eq!(result, FormulaValue::Number(0.05));

        // Test resolving a range
        let result = ctx.resolve_named_range("DataRange").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                assert_eq!(arr.len(), 2); // 2 rows
                assert_eq!(arr[0].len(), 2); // 2 columns
                assert_eq!(arr[0][0], FormulaValue::Number(100.0)); // A1
                assert_eq!(arr[0][1], FormulaValue::Number(200.0)); // B1
                assert_eq!(arr[1][0], FormulaValue::Number(10.0)); // A2
                assert_eq!(arr[1][1], FormulaValue::Number(20.0)); // B2
            }
            _ => panic!("Expected array result"),
        }

        // An unknown name is a value, so IFERROR can catch it
        let result = ctx.resolve_named_range("UnknownName").unwrap();
        assert_eq!(result, FormulaValue::Error(CellError::Name));

        // Test case-insensitive lookup
        let result = ctx.resolve_named_range("price").unwrap();
        assert_eq!(result, FormulaValue::Number(100.0));
        let result = ctx.resolve_named_range("TAXRATE").unwrap();
        assert_eq!(result, FormulaValue::Number(0.05));
    }

    #[test]
    fn test_named_range_formula() {
        // Test named range that contains a formula
        use duke_sheets_core::Workbook;

        let mut workbook = Workbook::new();

        // Set up some cell values
        {
            let sheet = workbook.worksheet_mut(0).unwrap();
            sheet
                .set_cell_value_at(0, 0, duke_sheets_core::CellValue::Number(10.0))
                .unwrap(); // A1
            sheet
                .set_cell_value_at(0, 1, duke_sheets_core::CellValue::Number(20.0))
                .unwrap(); // B1
            sheet
                .set_cell_value_at(0, 2, duke_sheets_core::CellValue::Number(30.0))
                .unwrap(); // C1
        }

        // Define a named range that contains a formula
        workbook.define_name("MySum", "=10+20+30").unwrap();

        let ctx = EvaluationContext::new(Some(&workbook), 0, 0, 0);

        // Test resolving a formula
        let result = ctx.resolve_named_range("MySum").unwrap();
        assert_eq!(result, FormulaValue::Number(60.0));
    }

    #[test]
    fn test_sequence_function() {
        // SEQUENCE(rows) - basic column of numbers
        let result = eval("=SEQUENCE(5)").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                assert_eq!(arr.len(), 5); // 5 rows
                assert_eq!(arr[0].len(), 1); // 1 column
                assert_eq!(arr[0][0], FormulaValue::Number(1.0));
                assert_eq!(arr[1][0], FormulaValue::Number(2.0));
                assert_eq!(arr[2][0], FormulaValue::Number(3.0));
                assert_eq!(arr[3][0], FormulaValue::Number(4.0));
                assert_eq!(arr[4][0], FormulaValue::Number(5.0));
            }
            _ => panic!("Expected array result"),
        }

        // SEQUENCE(rows, cols) - 2D array
        let result = eval("=SEQUENCE(3, 4)").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                assert_eq!(arr.len(), 3); // 3 rows
                assert_eq!(arr[0].len(), 4); // 4 columns
                                             // Row 1: 1, 2, 3, 4
                assert_eq!(arr[0][0], FormulaValue::Number(1.0));
                assert_eq!(arr[0][3], FormulaValue::Number(4.0));
                // Row 2: 5, 6, 7, 8
                assert_eq!(arr[1][0], FormulaValue::Number(5.0));
                assert_eq!(arr[1][3], FormulaValue::Number(8.0));
                // Row 3: 9, 10, 11, 12
                assert_eq!(arr[2][0], FormulaValue::Number(9.0));
                assert_eq!(arr[2][3], FormulaValue::Number(12.0));
            }
            _ => panic!("Expected array result"),
        }

        // SEQUENCE(rows, cols, start) - custom start
        let result = eval("=SEQUENCE(3, 2, 10)").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                assert_eq!(arr[0][0], FormulaValue::Number(10.0));
                assert_eq!(arr[0][1], FormulaValue::Number(11.0));
                assert_eq!(arr[1][0], FormulaValue::Number(12.0));
                assert_eq!(arr[2][1], FormulaValue::Number(15.0));
            }
            _ => panic!("Expected array result"),
        }

        // SEQUENCE(rows, cols, start, step) - custom step
        let result = eval("=SEQUENCE(4, 1, 2, 3)").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                // 2, 5, 8, 11 (step of 3)
                assert_eq!(arr[0][0], FormulaValue::Number(2.0));
                assert_eq!(arr[1][0], FormulaValue::Number(5.0));
                assert_eq!(arr[2][0], FormulaValue::Number(8.0));
                assert_eq!(arr[3][0], FormulaValue::Number(11.0));
            }
            _ => panic!("Expected array result"),
        }

        // SEQUENCE with negative step (countdown)
        let result = eval("=SEQUENCE(5, 1, 10, -2)").unwrap();
        match result {
            FormulaValue::Array { data: arr, .. } => {
                // 10, 8, 6, 4, 2
                assert_eq!(arr[0][0], FormulaValue::Number(10.0));
                assert_eq!(arr[1][0], FormulaValue::Number(8.0));
                assert_eq!(arr[4][0], FormulaValue::Number(2.0));
            }
            _ => panic!("Expected array result"),
        }

        // Error cases
        // rows < 1
        assert_eq!(
            eval("=SEQUENCE(0)").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
        // cols < 1
        assert_eq!(
            eval("=SEQUENCE(5, 0)").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
        // negative rows
        assert_eq!(
            eval("=SEQUENCE(-1)").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
    }
}
