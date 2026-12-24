//! Formula Abstract Syntax Tree types

use duke_sheets_core::{CellAddress, CellError, CellRange, Table, TableColumn};

/// Formula expression AST
#[derive(Debug, Clone, PartialEq)]
pub enum FormulaExpr {
    /// Numeric literal
    Number(f64),
    /// String literal
    String(String),
    /// Boolean literal
    Boolean(bool),
    /// Error literal
    Error(CellError),

    /// Single cell reference
    CellRef(CellReference),
    /// Range reference
    RangeRef(RangeReference),
    /// Named range or defined name
    NameRef(String),
    /// Structured table reference (e.g., Table1[Column1], Table1[[#Headers],[Col]])
    StructuredRef(StructuredReference),
    /// External workbook reference (e.g., [Book.xlsx]Sheet1!A1)
    ExternalRef(ExternalReference),

    /// Binary operation
    BinaryOp {
        op: BinaryOperator,
        left: Box<FormulaExpr>,
        right: Box<FormulaExpr>,
    },
    /// Unary operation
    UnaryOp {
        op: UnaryOperator,
        operand: Box<FormulaExpr>,
    },

    Function {
        name: String,
        args: Vec<FormulaExpr>,
    },

    /// A call of a computed function: `LAMBDA(x, x*2)(4)`.
    Call {
        callee: Box<FormulaExpr>,
        args: Vec<FormulaExpr>,
    },

    /// External add-in function call, e.g. `[1]!TBLink("Consolidated","CONSUL[3]",...)`.
    /// `book` is the external-workbook index/name between the brackets (`"1"`); `name` keeps
    /// the add-in function name verbatim (case preserved, e.g. `TBLink`, `cyedate`).
    /// Evaluated via a host callback (`EvaluationContext::external_fn`) rather than the
    /// built-in registry, so the host (browser) can resolve it against a server while the
    /// formula text stays untouched (and still resolves via the add-in in Excel).
    ExternalFunction {
        book: String,
        name: String,
        args: Vec<FormulaExpr>,
    },

    Array(Vec<Vec<FormulaExpr>>),

    /// Empty/omitted argument (e.g., the missing 4th arg in `XLOOKUP(x,a,b,,1)`)
    Empty,
}

impl FormulaExpr {
    /// Whether `test` holds for this expression or anything inside it.
    pub fn any(&self, test: &mut impl FnMut(&FormulaExpr) -> bool) -> bool {
        if test(self) {
            return true;
        }
        match self {
            FormulaExpr::BinaryOp { left, right, .. } => left.any(test) || right.any(test),
            FormulaExpr::UnaryOp { operand, .. } => operand.any(test),
            FormulaExpr::Function { args, .. } | FormulaExpr::ExternalFunction { args, .. } => {
                args.iter().any(|arg| arg.any(test))
            }
            FormulaExpr::Call { callee, args } => {
                callee.any(test) || args.iter().any(|arg| arg.any(test))
            }
            FormulaExpr::Array(rows) => rows.iter().flatten().any(|cell| cell.any(test)),
            _ => false,
        }
    }
}

/// Cell reference with optional sheet
#[derive(Debug, Clone, PartialEq)]
pub struct CellReference {
    pub sheet: Option<String>,
    pub address: CellAddress,
}

/// Range reference with optional sheet
#[derive(Debug, Clone, PartialEq)]
pub struct RangeReference {
    pub sheet: Option<String>,
    pub range: CellRange,
}

/// Binary operators
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BinaryOperator {
    // Arithmetic
    Add,
    Subtract,
    Multiply,
    Divide,
    Power,

    // Comparison
    Equal,
    NotEqual,
    LessThan,
    LessEqual,
    GreaterThan,
    GreaterEqual,

    // Text
    Concat,

    // Range
    Range,
    Union,
    Intersect,
}

/// Structured table reference
#[derive(Debug, Clone, PartialEq)]
pub struct StructuredReference {
    /// Table name (e.g., "Table1"). None for unqualified refs like [Column]
    pub table: Option<String>,
    /// Column name (e.g., "Column1"). None when only specifiers are used
    pub column: Option<String>,
    /// The last column of `[First]:[Last]`
    pub last_column: Option<String>,
    /// Special item specifiers (#All, #Data, #Headers, #Totals, #This Row)
    pub specifiers: Vec<StructuredRefSpecifier>,
}

impl StructuredReference {
    /// The first and last sheet column meant, or `None` if the table has no such column.
    pub fn columns(&self, table: &Table) -> Option<(u16, u16)> {
        let area = &table.reference;
        let Some(first) = &self.column else {
            return Some((area.start.col, area.end.col));
        };
        let position = |name: &str| {
            let is_named = |column: &TableColumn| {
                column.name.trim().to_lowercase() == name.trim().to_lowercase()
            };
            Some(area.start.col + table.columns.iter().position(is_named)? as u16)
        };
        let first = position(first)?;
        let last = self.last_column.as_deref().map_or(Some(first), position)?;
        Some((first.min(last), first.max(last)))
    }
}

/// Structured reference specifier keywords
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StructuredRefSpecifier {
    All,
    Data,
    Headers,
    Totals,
    ThisRow,
}

/// External workbook reference
#[derive(Debug, Clone, PartialEq)]
pub struct ExternalReference {
    /// Workbook filename (e.g., "Book1.xlsx")
    pub book: String,
    /// Sheet name (optional, e.g., "Sheet1")
    pub sheet: Option<String>,
    pub area: CellRange,
}

/// Unary operators
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnaryOperator {
    Negate,
    /// Unary plus (e.g. `=+A1`). A value-coercing no-op, but Excel preserves
    /// it as a distinct token (PtgUplus) for round-trip fidelity.
    Plus,
    Percent,
    /// Explicit parentheses (e.g. `=(A1+A2)`). Semantically a no-op, but Excel
    /// preserves every paren pair as a postfix PtgParen token — including
    /// redundant and nested parens — so we model it to round-trip exactly.
    Paren,
    /// Implicit intersection operator (@) - selects a single value from a range
    ImplicitIntersection,
    /// Spill range operator (#) - references the entire spill range of a cell
    SpillRange,
}
