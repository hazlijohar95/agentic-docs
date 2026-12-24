//! What a function does with an argument larger than it asked for.
//!
//! Two facts about each function live here, so the functions themselves only ever
//! see plain values and full arrays:
//!
//! - whether an argument is a single value, in which case an array there runs the
//!   function once per element (`LEN(A1:A9)` gives nine lengths);
//! - whether the repeated tail of a [`SparseArray`](crate::array::SparseArray) can
//!   change the answer. If it can, or if nobody has said, the array is written out.

use crate::array::{combine, SparseArray, View};
use crate::error::FormulaResult;
use duke_sheets_core::CellError;

use crate::evaluator::FormulaValue;

/// Functions whose every argument is one number.
const NUMBERS: &[&str] = &[
    "ABS",
    "ACOS",
    "ACOSH",
    "ACOT",
    "ACOTH",
    "ASIN",
    "ASINH",
    "ATAN",
    "ATAN2",
    "ATANH",
    "BASE",
    "BITAND",
    "BITLSHIFT",
    "BITOR",
    "BITRSHIFT",
    "BITXOR",
    "CEILING",
    "CEILING.MATH",
    "CEILING.PRECISE",
    "COMBIN",
    "COMBINA",
    "COS",
    "COSH",
    "COT",
    "COTH",
    "CSC",
    "CSCH",
    "DEGREES",
    "EVEN",
    "EXP",
    "FACT",
    "FACTDOUBLE",
    "FLOOR",
    "FLOOR.MATH",
    "FLOOR.PRECISE",
    "INT",
    "ISO.CEILING",
    "LN",
    "LOG",
    "LOG10",
    "MOD",
    "MROUND",
    "ODD",
    "PERMUT",
    "POWER",
    "QUOTIENT",
    "RADIANS",
    "ROMAN",
    "ROUND",
    "ROUNDDOWN",
    "ROUNDUP",
    "SEC",
    "SECH",
    "SIGN",
    "SIN",
    "SINH",
    "SQRT",
    "SQRTPI",
    "TAN",
    "TANH",
    "TRUNC",
    // Finance
    "CUMIPMT",
    "CUMPRINC",
    "DB",
    "DDB",
    "EFFECT",
    "FV",
    "IPMT",
    "ISPMT",
    "NOMINAL",
    "NPER",
    "PDURATION",
    "PMT",
    "PPMT",
    "PV",
    "RATE",
    "RRI",
    "SLN",
    "SYD",
    "VDB",
];

/// Functions that add up, average or rank whatever numbers they are given.
const AGGREGATES: &[&str] = &[
    "AVEDEV",
    "AVERAGE",
    "COUNT",
    "DEVSQ",
    "GEOMEAN",
    "HARMEAN",
    "KURT",
    "LARGE",
    "MAX",
    "MEDIAN",
    "MIN",
    "MODE",
    "MODE.MULT",
    "MODE.SNGL",
    "PRODUCT",
    "SKEW",
    "SKEW.P",
    "SMALL",
    "STDEV",
    "STDEV.P",
    "STDEV.S",
    "STDEVP",
    "SUM",
    "SUMSQ",
    "VAR",
    "VAR.P",
    "VAR.S",
    "VARP",
];

/// `"2"`, TRUE and nothing at all are numbers when typed into an aggregate, though text
/// and logicals it finds in cells are left out: `SUM("2",TRUE)` is 3.
pub(crate) fn typed_in(function: &str, value: FormulaValue) -> FormulaValue {
    if !AGGREGATES.contains(&function) {
        return value;
    }
    match &value {
        FormulaValue::Empty => FormulaValue::Number(0.0),
        FormulaValue::Boolean(_) | FormulaValue::String(_) => match value.as_number() {
            Some(number) => FormulaValue::Number(number),
            None if function == "COUNT" => value,
            None => FormulaValue::Error(CellError::Value),
        },
        _ => value,
    }
}

/// Other functions whose every argument is a single value.
const SINGLE_VALUE: &[&str] = &[
    // Text
    "ARABIC",
    "DECIMAL",
    "ASC",
    "CHAR",
    "CLEAN",
    "CODE",
    "CONCATENATE",
    "DBCS",
    "DOLLAR",
    "EXACT",
    "FIND",
    "FINDB",
    "FIXED",
    "LEFT",
    "LEFTB",
    "LEN",
    "LENB",
    "LOWER",
    "MID",
    "MIDB",
    "NUMBERVALUE",
    "PROPER",
    "REPLACE",
    "REPLACEB",
    "REPT",
    "RIGHT",
    "RIGHTB",
    "SEARCH",
    "SEARCHB",
    "SUBSTITUTE",
    "TEXT",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TRIM",
    "UNICHAR",
    "UNICODE",
    "UPPER",
    "VALUE",
    // Tests
    "ERROR.TYPE",
    "ISBLANK",
    "ISERR",
    "ISERROR",
    "ISEVEN",
    "ISLOGICAL",
    "ISNA",
    "ISNONTEXT",
    "ISNUMBER",
    "ISODD",
    "ISTEXT",
    "NOT",
    // Dates
    "DATE",
    "DATEDIF",
    "DATEVALUE",
    "DAY",
    "DAYS",
    "DAYS360",
    "EDATE",
    "EOMONTH",
    "HOUR",
    "ISOWEEKNUM",
    "MINUTE",
    "MONTH",
    "SECOND",
    "TIME",
    "TIMEVALUE",
    "WEEKDAY",
    "WEEKNUM",
    "YEAR",
    "YEARFRAC",
];

/// Whether argument `index` of `function` is a single value.
pub(crate) fn takes_single_value(function: &str, index: usize) -> bool {
    match function {
        "COUNTIF" | "SUMIF" | "AVERAGEIF" => index == 1,
        "COUNTIFS" => index % 2 == 1,
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => index > 0 && index % 2 == 0,
        "MATCH" | "XMATCH" | "LOOKUP" | "XLOOKUP" | "RANK" | "RANK.EQ" | "RANK.AVG" => index == 0,
        "VLOOKUP" | "HLOOKUP" => index == 0 || index == 2,
        "INDEX" => index > 0,
        "LARGE" | "SMALL" | "PERCENTILE" | "PERCENTILE.INC" | "PERCENTILE.EXC" | "QUARTILE"
        | "QUARTILE.INC" | "QUARTILE.EXC" => index == 1,
        "NETWORKDAYS" | "WORKDAY" => index < 2,
        _ => NUMBERS.contains(&function) || SINGLE_VALUE.contains(&function),
    }
}

enum Tail {
    /// The function reads sparse arrays itself.
    Handled,
    /// Repeating a value changes nothing, as in MAX.
    Repeats,
    /// Blank cells change nothing.
    Blank,
    /// Neither blank cells nor zeros change anything.
    BlankOrZero,
    /// The whole array is needed.
    Matters,
}

fn tail(function: &str) -> Tail {
    match function {
        "ROWS" | "COLUMNS" | "COUNTBLANK" | "SUMPRODUCT" | "SUMIF" | "SUMIFS" | "COUNTIF"
        | "COUNTIFS" | "AVERAGEIF" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" | "MATCH" | "XMATCH"
        | "XLOOKUP" | "VLOOKUP" | "HLOOKUP" | "ISREF" | "DAVERAGE" | "DCOUNT" | "DCOUNTA"
        | "DGET" | "DMAX" | "DMIN" | "DPRODUCT" | "DSTDEV" | "DSTDEVP" | "DSUM" | "DVAR"
        | "DVARP" => Tail::Handled,
        "MAX" | "MIN" | "MAXA" | "MINA" | "AND" | "OR" => Tail::Repeats,
        "SUM" | "SUMSQ" => Tail::BlankOrZero,
        "AGGREGATE" | "AVEDEV" | "AVERAGE" | "AVERAGEA" | "CONCAT" | "COUNT" | "COUNTA"
        | "DEVSQ" | "GEOMEAN" | "HARMEAN" | "IRR" | "KURT" | "LARGE" | "MEDIAN" | "MODE"
        | "MODE.MULT" | "MODE.SNGL" | "NPV" | "PERCENTILE" | "PERCENTILE.EXC"
        | "PERCENTILE.INC" | "PERCENTRANK" | "PERCENTRANK.EXC" | "PERCENTRANK.INC" | "PRODUCT"
        | "QUARTILE" | "QUARTILE.EXC" | "QUARTILE.INC" | "RANK" | "RANK.AVG" | "RANK.EQ"
        | "SKEW" | "SKEW.P" | "SMALL" | "STDEV" | "STDEV.P" | "STDEV.S" | "STDEVA" | "STDEVP"
        | "STDEVPA" | "SUBTOTAL" | "TRIMMEAN" | "VAR" | "VAR.P" | "VAR.S" | "VARA" | "VARP"
        | "VARPA" => Tail::Blank,
        _ => Tail::Matters,
    }
}

fn is_blank(value: &FormulaValue) -> bool {
    matches!(value, FormulaValue::Empty)
}

fn is_blank_or_zero(value: &FormulaValue) -> bool {
    match value {
        FormulaValue::Number(number) => *number == 0.0,
        other => is_blank(other),
    }
}

/// Call `function` with `args` in the shapes it understands.
pub(crate) fn call(
    function: &str,
    args: Vec<FormulaValue>,
    implementation: impl Fn(&[FormulaValue]) -> FormulaResult<FormulaValue>,
) -> FormulaResult<FormulaValue> {
    let implementation = |values: &[FormulaValue]| {
        let is_other = |value: &FormulaValue| {
            matches!(value, FormulaValue::String(_) | FormulaValue::Boolean(_))
        };
        if !values.iter().any(is_other) || !NUMBERS.contains(&function) {
            return implementation(values);
        }
        // "12" and TRUE are numbers wherever a number is expected.
        let number = |value: &FormulaValue| match value.as_number() {
            Some(number) if is_other(value) => FormulaValue::Number(number),
            _ => value.clone(),
        };
        implementation(&values.iter().map(number).collect::<Vec<_>>())
    };
    let is_array = |value: &FormulaValue| {
        matches!(value, FormulaValue::Array { .. } | FormulaValue::Sparse(_))
    };
    let lifted: Vec<usize> = (0..args.len())
        .filter(|&index| is_array(&args[index]) && takes_single_value(function, index))
        .collect();

    if function == "FILTER" {
        if let Some(args) = trimmed_filter(&args) {
            return implementation(&args);
        }
    }
    let mut prepared: Vec<FormulaValue> = args
        .iter()
        .enumerate()
        .map(|(index, value)| match value {
            FormulaValue::Sparse(array) if !lifted.contains(&index) => prepare(function, array),
            other => other.clone(),
        })
        .collect();
    if lifted.is_empty() {
        return implementation(&prepared);
    }

    let arrays: Vec<&FormulaValue> = lifted.iter().map(|&index| &args[index]).collect();
    let mut failure = None;
    let result = combine(&arrays, |cells| {
        for (&index, cell) in lifted.iter().zip(cells) {
            prepared[index] = (*cell).clone();
        }
        match implementation(&prepared) {
            // One element has room for one value.
            Ok(value) => View::new(&value).at(0, 0).clone(),
            Err(error) => {
                failure.get_or_insert(error);
                FormulaValue::Empty
            }
        }
    });
    failure.map_or(Ok(result), Err)
}

fn prepare(function: &str, array: &SparseArray) -> FormulaValue {
    let drop_tail = match tail(function) {
        Tail::Handled => return FormulaValue::Sparse(Box::new(array.clone())),
        Tail::Repeats => true,
        Tail::Blank => array.tail_is(is_blank),
        Tail::BlankOrZero => array.tail_is(is_blank_or_zero),
        Tail::Matters => false,
    };
    if drop_tail {
        FormulaValue::Array {
            data: array.data.clone(),
            source: array.source.clone(),
        }
    } else {
        array.clone().expand()
    }
}

/// `FILTER(A:C, B:B="x")`: when the tail isn't kept, only the stored rows matter.
fn trimmed_filter(args: &[FormulaValue]) -> Option<Vec<FormulaValue>> {
    let [FormulaValue::Sparse(values), FormulaValue::Sparse(keep), rest @ ..] = args else {
        return None;
    };
    let rejected = |value: &FormulaValue| {
        matches!(value, FormulaValue::Boolean(false) | FormulaValue::Empty)
            || matches!(value, FormulaValue::Number(number) if *number == 0.0)
    };
    let by_row = values.rows == keep.rows && keep.cols == 1 && values.data.width() == values.cols;
    if !by_row || !keep.tail_is(rejected) {
        return None;
    }
    let rows = values.data.len().max(keep.data.len());
    let stretch = |array: &SparseArray| {
        SparseArray {
            rows,
            source: None,
            ..array.clone()
        }
        .expand()
    };
    let mut trimmed = vec![stretch(values), stretch(keep)];
    trimmed.extend(rest.iter().cloned());
    Some(trimmed)
}
