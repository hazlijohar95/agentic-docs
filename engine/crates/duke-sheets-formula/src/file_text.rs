//! Formulas as `.xlsx` files store them, which is not quite how people write them.
//!
//! - Functions added since Excel 2007 carry a prefix (`_xlfn.XLOOKUP`), and so do the
//!   names inside LET and LAMBDA (`_xlpm.x`). Without it Excel shows `#NAME?`.
//! - `D1#`, `@A:A` and `[@Price]` have longer spellings.
//! - A formula that works on whole arrays is stored as an array formula. Any other
//!   formula takes one cell from each range, the one level with it, which is what
//!   `@` says out loud.

use crate::ast::{BinaryOperator, FormulaExpr, StructuredRefSpecifier, UnaryOperator};
use crate::functions::registry;
use crate::shape::takes_single_value;
use crate::sheets::quoted;

const FUNCTION: &str = "_xlfn.";
const WORKSHEET_FUNCTION: &str = "_xlws.";
const PARAMETER: &str = "_xlpm.";
// Not in the published format description; from files seen in the wild.
const OPTIONAL_PARAMETER: &str = "_xlop.";

/// Functions without a number in the original function table that Excel nevertheless
/// stores without a prefix.
const NEVER_PREFIXED: &[&str] = &[
    "EUROCONVERT",
    "ISO.CEILING",
    "JIS",
    "NETWORKDAYS.INTL",
    "WORKDAY.INTL",
];

/// Functions that work on arrays however they are used.
const ARRAY_FUNCTIONS: &[&str] = &[
    "BYCOL",
    "BYROW",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "DROP",
    "EXPAND",
    "FILTER",
    "HSTACK",
    "LAMBDA",
    "MAKEARRAY",
    "MAP",
    "RANDARRAY",
    "REDUCE",
    "SCAN",
    "SEQUENCE",
    "SORT",
    "SORTBY",
    "TAKE",
    "TEXTSPLIT",
    "TOCOL",
    "TOROW",
    "TRIMRANGE",
    "UNIQUE",
    "VSTACK",
    "WRAPCOLS",
    "WRAPROWS",
];

/// The spelling for a file. `array` says whether it will be stored as an array formula.
pub fn to_file(formula: &str, array: bool) -> String {
    let pieces = split(formula);
    let mut writer = Writer {
        pieces: &pieces,
        out: String::with_capacity(formula.len() + 16),
        scopes: Vec::new(),
        reference_start: 0,
        array,
    };
    writer.run(0, pieces.len());
    writer.out
}

/// The spelling for people.
pub fn from_file(formula: &str) -> String {
    if !formula.contains("_xl") {
        return formula.to_string();
    }
    let pieces = split(formula);
    let mut out = String::with_capacity(formula.len());
    let mut index = 0;
    while index < pieces.len() {
        let Piece::Word(word) = pieces[index] else {
            out.push_str(pieces[index].text());
            index += 1;
            continue;
        };
        let end = if pieces.get(index + 1) == Some(&Piece::Symbol("(")) {
            closing(&pieces, index + 1)
        } else {
            None
        };
        let bare = strip(word, FUNCTION);
        let inner = |end: usize| from_file(&join(&pieces[index + 2..end]));
        match end {
            Some(end) if bare.len() < word.len() && bare.eq_ignore_ascii_case("ANCHORARRAY") => {
                out.push_str(&inner(end));
                out.push('#');
                index = end + 1;
            }
            Some(end) if bare.len() < word.len() && bare.eq_ignore_ascii_case("SINGLE") => {
                let single = primary_end(&pieces, index + 2) == Some(end);
                out.push_str(if single { "@" } else { "@(" });
                out.push_str(&inner(end));
                out.push_str(if single { "" } else { ")" });
                index = end + 1;
            }
            _ => {
                if strip(word, OPTIONAL_PARAMETER).len() < word.len()
                    && is_declaration(&pieces, index)
                {
                    out.push('[');
                    out.push_str(strip(word, OPTIONAL_PARAMETER));
                    out.push(']');
                } else {
                    out.push_str(strip(
                        strip(strip(bare, WORKSHEET_FUNCTION), PARAMETER),
                        OPTIONAL_PARAMETER,
                    ));
                }
                index += 1;
            }
        }
    }
    out
}

/// Write `@` where a formula that isn't an array formula takes one cell from a range:
/// `A:A*2` is `@A:A*2`. Only where that is certain, which is outside functions that
/// may want the range itself.
pub fn mark_intersections(formula: &str, is_range: &dyn Fn(&str) -> bool) -> String {
    let pieces = split(formula);
    let mut out = String::with_capacity(formula.len() + 4);
    let mut scopes: Vec<Scope> = Vec::new();
    let mut index = 0;
    while index < pieces.len() {
        let one_cell = scopes.last().is_none_or(Scope::takes_one_cell);
        if let Some((end, reference)) = reference(&pieces, index) {
            let many = match reference {
                Reference::Cells => true,
                Reference::Name(name) => is_range(name),
                Reference::Cell => false,
            };
            let before = out.trim_end().chars().next_back();
            let after = pieces.get(end).map(Piece::text);
            let joined = matches!(before, Some('@' | ':'))
                || matches!(after, Some(":" | "#" | "("))
                || (after == Some(" ")
                    && next_word(&pieces, end).is_some_and(|next| pieces[next].starts_reference()))
                || (out.ends_with(' ')
                    && before.is_some_and(|c| c.is_alphanumeric() || c == ']' || c == ')'));
            if many && one_cell && !joined {
                out.push('@');
            }
            out.push_str(&join(&pieces[index..end]));
            index = end;
            continue;
        }
        follow(&mut scopes, &pieces, index);
        out.push_str(pieces[index].text());
        index += 1;
    }
    out
}

/// Whether `formula` has to be stored as an array formula to keep its meaning.
/// `is_range` says which names stand for more than one cell.
pub fn works_on_arrays(formula: &FormulaExpr, is_range: &dyn Fn(&str) -> bool) -> bool {
    needs_array(formula, Wanted::Value, is_range)
}

#[derive(Clone, Copy, PartialEq)]
enum Wanted {
    /// One value.
    Value,
    /// Whatever there is: a range is passed on as it is.
    Anything,
    /// An array, as SUMPRODUCT always asks for.
    Array,
}

fn needs_array(formula: &FormulaExpr, wanted: Wanted, is_range: &dyn Fn(&str) -> bool) -> bool {
    let inside = |formula: &FormulaExpr, wanted| needs_array(formula, wanted, is_range);
    let value = wanted == Wanted::Value;
    match formula {
        FormulaExpr::RangeRef(range) => value && range.range.start != range.range.end,
        FormulaExpr::NameRef(name) => value && is_range(name),
        FormulaExpr::StructuredRef(reference) => {
            value
                && !reference
                    .specifiers
                    .contains(&StructuredRefSpecifier::ThisRow)
        }
        FormulaExpr::UnaryOp {
            op: UnaryOperator::ImplicitIntersection,
            ..
        } => false,
        FormulaExpr::UnaryOp {
            op: UnaryOperator::SpillRange,
            ..
        } => value,
        FormulaExpr::BinaryOp {
            op: BinaryOperator::Range,
            ..
        } => value,
        FormulaExpr::BinaryOp {
            op: BinaryOperator::Union | BinaryOperator::Intersect,
            ..
        } => false,
        FormulaExpr::UnaryOp { operand, .. } => inside(operand, operand_of(wanted)),
        FormulaExpr::BinaryOp { left, right, .. } => {
            inside(left, operand_of(wanted)) || inside(right, operand_of(wanted))
        }
        FormulaExpr::Call { .. } => true,
        FormulaExpr::Function { name, args } => {
            let name = bare_name(name);
            ARRAY_FUNCTIONS.contains(&name.as_str())
                || args.iter().enumerate().any(|(index, arg)| {
                    let wanted = match name.as_str() {
                        "SUMPRODUCT" => Wanted::Array,
                        // These hand on what they pick.
                        "IF" | "CHOOSE" if index > 0 => wanted,
                        "IF" | "CHOOSE" | "IFERROR" | "IFNA" => Wanted::Value,
                        "LET" if index + 1 == args.len() => wanted,
                        _ if takes_single_value(&name, index) => Wanted::Value,
                        _ => Wanted::Anything,
                    };
                    inside(arg, wanted)
                })
        }
        _ => false,
    }
}

fn operand_of(wanted: Wanted) -> Wanted {
    if wanted == Wanted::Array {
        Wanted::Array
    } else {
        Wanted::Value
    }
}

fn bare_name(word: &str) -> String {
    strip(strip(word, FUNCTION), WORKSHEET_FUNCTION).to_ascii_uppercase()
}

fn strip<'a>(word: &'a str, prefix: &str) -> &'a str {
    match word.get(..prefix.len()) {
        Some(start) if start.eq_ignore_ascii_case(prefix) => &word[prefix.len()..],
        _ => word,
    }
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum Piece<'a> {
    /// `"text"`
    Text(&'a str),
    /// `'Sheet name'`
    Quoted(&'a str),
    /// `[...]` with everything inside
    Bracket(&'a str),
    /// A name, function, cell address or number
    Word(&'a str),
    /// `#REF!`
    Error(&'a str),
    Symbol(&'a str),
}

impl<'a> Piece<'a> {
    fn text(&self) -> &'a str {
        match *self {
            Piece::Text(text)
            | Piece::Quoted(text)
            | Piece::Bracket(text)
            | Piece::Word(text)
            | Piece::Error(text)
            | Piece::Symbol(text) => text,
        }
    }

    fn starts_reference(&self) -> bool {
        matches!(self, Piece::Word(_) | Piece::Quoted(_) | Piece::Bracket(_))
    }
}

const ERRORS: &[&str] = &[
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#SPILL!",
    "#CALC!",
    "#GETTING_DATA",
];

fn split<'a>(formula: &'a str) -> Vec<Piece<'a>> {
    let mut pieces = Vec::new();
    let mut rest = formula;
    while let Some(first) = rest.chars().next() {
        let quoted = |quote: char| {
            // A doubled quote stays inside.
            let mut chars = rest.char_indices().skip(1).peekable();
            while let Some((at, c)) = chars.next() {
                if c == quote {
                    if chars.peek().is_some_and(|(_, next)| *next == quote) {
                        chars.next();
                    } else {
                        return at + 1;
                    }
                }
            }
            rest.len()
        };
        let is_word = |c: char| {
            c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '$' | '?') || !c.is_ascii()
        };
        let (length, make): (usize, fn(&'a str) -> Piece<'a>) = match first {
            '"' => (quoted('"'), Piece::Text),
            '\'' => (quoted('\''), Piece::Quoted),
            '[' => (bracket_length(rest), Piece::Bracket),
            '#' => match ERRORS.iter().find(|error| rest.starts_with(**error)) {
                Some(error) => (error.len(), Piece::Error),
                None => (1, Piece::Symbol),
            },
            c if is_word(c) => (
                rest.find(|c| !is_word(c)).unwrap_or(rest.len()),
                Piece::Word,
            ),
            c => (c.len_utf8(), Piece::Symbol),
        };
        let (piece, after) = rest.split_at(length);
        pieces.push(make(piece));
        rest = after;
    }
    pieces
}

fn bracket_length(text: &str) -> usize {
    let mut depth = 0usize;
    let mut chars = text.char_indices();
    while let Some((at, c)) = chars.next() {
        match c {
            // An apostrophe escapes the next character in a column name.
            '\'' => {
                chars.next();
            }
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return at + 1;
                }
            }
            _ => {}
        }
    }
    text.len()
}

fn join(pieces: &[Piece]) -> String {
    pieces.iter().map(Piece::text).collect()
}

/// An unquoted `Costs!` or `Jan:Dec!` at `index`: the name, and where its `!` is.
fn sheet_name(pieces: &[Piece], index: usize) -> Option<(String, usize)> {
    match &pieces[index..] {
        [Piece::Word(name), Piece::Symbol("!"), ..] => Some((name.to_string(), index + 1)),
        [Piece::Word(first), Piece::Symbol(":"), Piece::Word(last), Piece::Symbol("!"), ..] => {
            Some((format!("{first}:{last}"), index + 3))
        }
        _ => None,
    }
}

/// The next piece from `index` on that isn't a space.
fn next_word(pieces: &[Piece], index: usize) -> Option<usize> {
    (index..pieces.len()).find(|&at| !pieces[at].text().trim().is_empty())
}

/// The parenthesis that closes the one at `open`.
fn closing(pieces: &[Piece], open: usize) -> Option<usize> {
    let mut depth = 0usize;
    for (index, piece) in pieces.iter().enumerate().skip(open) {
        match piece.text() {
            "(" => depth += 1,
            ")" => {
                depth -= 1;
                if depth == 0 {
                    return Some(index);
                }
            }
            _ => {}
        }
    }
    None
}

enum Reference<'a> {
    Cell,
    Cells,
    Name(&'a str),
}

/// The reference that starts at `index`, and where it ends.
fn reference<'a>(pieces: &[Piece<'a>], index: usize) -> Option<(usize, Reference<'a>)> {
    let symbol = |at: usize, text: &str| pieces.get(at) == Some(&Piece::Symbol(text));
    // `Sheet!`, `'My sheet'!`, `[1]Sheet!` or nothing
    let after_sheet = |at: usize| {
        let name = if matches!(pieces.get(at), Some(Piece::Bracket(_))) {
            at + 1
        } else {
            at
        };
        if matches!(pieces.get(name), Some(Piece::Word(_) | Piece::Quoted(_)))
            && symbol(name + 1, "!")
        {
            name + 2
        } else {
            at
        }
    };
    let start = after_sheet(index);
    // `[Price]`, without its table
    if let (true, Some(Piece::Bracket(column))) = (start == index, pieces.get(index)) {
        if symbol(index + 1, "!") {
            // `[1]!Function(...)` in another workbook
            return None;
        }
        return Some((index + 1, table_part(column)));
    }
    let Some(Piece::Word(word)) = pieces.get(start) else {
        return None;
    };
    if let Some(Piece::Bracket(column)) = pieces.get(start + 1) {
        return Some((start + 2, table_part(column)));
    }
    if symbol(start + 1, "(") {
        return None;
    }
    if symbol(start + 1, ":") {
        let end = after_sheet(start + 2);
        let is_corner = |word: &str| {
            let bare = word.replace('$', "");
            let letters = bare.trim_end_matches(|c: char| c.is_ascii_digit());
            letters.len() <= 3 && letters.chars().all(|c| c.is_ascii_alphabetic())
        };
        return match pieces.get(end) {
            Some(Piece::Word(last))
                if is_corner(word) && is_corner(last) && !symbol(end + 1, "(") =>
            {
                Some((
                    end + 1,
                    if word == last && is_cell(word) {
                        Reference::Cell
                    } else {
                        Reference::Cells
                    },
                ))
            }
            _ => None,
        };
    }
    if word.starts_with(|c: char| c.is_ascii_digit()) {
        return None;
    }
    Some((
        start + 1,
        if is_cell(word) {
            Reference::Cell
        } else {
            Reference::Name(word)
        },
    ))
}

fn is_cell(word: &str) -> bool {
    duke_sheets_core::CellAddress::parse(word).is_ok()
}

fn table_part(column: &str) -> Reference<'static> {
    // `[#This Row]`, `[@Price]` and `[#Totals]` are one row; `[#Headers]` too.
    if column.contains('#') || column.starts_with("[@") {
        Reference::Cell
    } else {
        Reference::Cells
    }
}

/// Where the operand of `@` that starts at `index` ends.
fn primary_end(pieces: &[Piece], index: usize) -> Option<usize> {
    if let Some((end, _)) = reference(pieces, index) {
        return Some(end);
    }
    let open = if matches!(pieces.get(index), Some(Piece::Word(_))) {
        index + 1
    } else {
        index
    };
    (pieces.get(open)? == &Piece::Symbol("("))
        .then(|| closing(pieces, open))
        .flatten()
        .map(|end| end + 1)
}

/// What encloses the current position: a call, a group or an array constant.
struct Scope {
    function: String,
    argument: usize,
    /// Whether the whole call sits where one value is wanted.
    outside_takes_one_cell: bool,
    /// Names LET or LAMBDA has introduced so far.
    names: Vec<String>,
    /// LET's latest name, which its own value can't use yet.
    pending: Option<String>,
}

impl Scope {
    fn takes_one_cell(&self) -> bool {
        self.outside_takes_one_cell
            && match self.function.as_str() {
                "" | "IF" | "IFERROR" | "IFNA" | "CHOOSE" => true,
                "{" => false,
                function => takes_single_value(function, self.argument),
            }
    }
}

/// Keep `scopes` in step with the piece at `index`.
fn follow(scopes: &mut Vec<Scope>, pieces: &[Piece], index: usize) {
    match pieces[index].text() {
        open @ ("(" | "{") => {
            let function = match index.checked_sub(1).map(|before| pieces[before]) {
                _ if open == "{" => "{".to_string(),
                Some(Piece::Word(word)) => bare_name(word),
                _ => String::new(),
            };
            scopes.push(Scope {
                function,
                argument: 0,
                outside_takes_one_cell: scopes.last().is_none_or(Scope::takes_one_cell),
                names: Vec::new(),
                pending: None,
            });
        }
        ")" | "}" => {
            scopes.pop();
        }
        "," => {
            if let Some(scope) = scopes.last_mut() {
                scope.argument += 1;
                if scope.argument % 2 == 0 || scope.function == "LAMBDA" {
                    scope.names.extend(scope.pending.take());
                }
            }
        }
        _ => {}
    }
}

/// Whether the word at `index` is a whole argument with another after it.
fn is_declaration(pieces: &[Piece], index: usize) -> bool {
    let before = pieces[..index]
        .iter()
        .rev()
        .find(|piece| !piece.text().trim().is_empty());
    matches!(before.map(Piece::text), Some("(" | ","))
        && next_word(pieces, index + 1).is_some_and(|next| pieces[next].text() == ",")
}

struct Writer<'a> {
    pieces: &'a [Piece<'a>],
    out: String,
    scopes: Vec<Scope>,
    /// Where in `out` the latest reference starts, for the `#` that may follow it.
    reference_start: usize,
    array: bool,
}

impl Writer<'_> {
    fn run(&mut self, start: usize, end: usize) {
        let mut index = start;
        while index < end {
            let piece = self.pieces[index];
            let continues = matches!(
                index.checked_sub(1).map(|at| self.pieces[at].text()),
                Some("!" | ":")
            );
            if piece.starts_reference() && !continues {
                self.reference_start = self.out.len();
            }
            if let Some((name, after)) = sheet_name(self.pieces, index).filter(|_| !continues) {
                self.out.push_str(&quoted(&name));
                index = after;
                continue;
            }
            match piece {
                Piece::Word(word) => self.word(index, word),
                Piece::Bracket(text) => self.bracket(index, text),
                Piece::Symbol("#") => {
                    self.out
                        .insert_str(self.reference_start, "_xlfn.ANCHORARRAY(");
                    self.out.push(')');
                }
                Piece::Symbol("@") => {
                    let operand = next_word(self.pieces, index + 1).unwrap_or(end);
                    let after = primary_end(self.pieces, operand).unwrap_or(end).min(end);
                    let one_cell = self.scopes.last().is_none_or(Scope::takes_one_cell);
                    let implied =
                        !self.array && one_cell && reference(self.pieces, operand).is_some();
                    self.out
                        .push_str(if implied { "" } else { "_xlfn.SINGLE(" });
                    self.run(operand, after);
                    self.out.push_str(if implied { "" } else { ")" });
                    index = after;
                    continue;
                }
                other => {
                    follow(&mut self.scopes, self.pieces, index);
                    self.out.push_str(other.text());
                }
            }
            index += 1;
        }
    }

    fn word(&mut self, index: usize, word: &str) {
        let next = self.pieces.get(index + 1).map(Piece::text);
        let previous = index.checked_sub(1).map(|at| self.pieces[at].text());
        if previous != Some("!")
            && next != Some("!")
            && next.is_none_or(|next| !next.starts_with('['))
        {
            if self.declares(index) {
                let scope = self
                    .scopes
                    .last_mut()
                    .expect("a declaration is inside a call");
                scope.pending = Some(word.to_string());
                self.out.push_str(PARAMETER);
            } else if self.is_parameter(word) {
                self.out.push_str(PARAMETER);
            } else if next == Some("(") {
                let name = word.to_ascii_uppercase();
                let is_new = registry()
                    .get(&name)
                    .is_some_and(|function| function.iftab.is_none());
                if is_new && !NEVER_PREFIXED.contains(&name.as_str()) {
                    self.out.push_str(FUNCTION);
                    if matches!(name.as_str(), "FILTER" | "SORT") {
                        self.out.push_str(WORKSHEET_FUNCTION);
                    }
                    self.out.push_str(&name);
                    return;
                }
            }
        }
        self.out.push_str(word);
    }

    fn bracket(&mut self, index: usize, text: &str) {
        let inside = text.trim_start_matches('[').trim_end_matches(']');
        if self
            .scopes
            .last()
            .is_some_and(|scope| scope.function == "LAMBDA")
            && is_declaration(self.pieces, index)
        {
            let scope = self.scopes.last_mut().expect("checked above");
            scope.pending = Some(inside.to_string());
            self.out.push_str(OPTIONAL_PARAMETER);
            self.out.push_str(inside);
        } else if let Some(columns) = text
            .strip_prefix("[@")
            .and_then(|rest| rest.strip_suffix(']'))
        {
            if columns.is_empty() {
                self.out.push_str("[#This Row]");
            } else if columns.starts_with('[') {
                self.out.push_str(&format!("[[#This Row],{columns}]"));
            } else {
                self.out.push_str(&format!("[[#This Row],[{columns}]]"));
            }
        } else {
            self.out.push_str(text);
        }
    }

    /// Whether the word at `index` introduces a name.
    fn declares(&self, index: usize) -> bool {
        self.scopes
            .last()
            .is_some_and(|scope| match scope.function.as_str() {
                "LET" => scope.argument % 2 == 0,
                "LAMBDA" => true,
                _ => false,
            })
            && is_declaration(self.pieces, index)
    }

    fn is_parameter(&self, word: &str) -> bool {
        self.scopes.iter().any(|scope| {
            scope
                .names
                .iter()
                .any(|name| name.eq_ignore_ascii_case(word))
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn both_ways(people: &str, file: &str) {
        assert_eq!(to_file(people, true), file);
        assert_eq!(from_file(file), people);
    }

    #[test]
    fn every_new_function_has_the_prefix_microsoft_lists() {
        let listed: Vec<&str> = include_str!("../tests/fixtures/ms-xlsx-future-functions.txt")
            .lines()
            .filter(|line| !line.starts_with('#'))
            .collect();
        let bare = |stored: &str| bare_name(stored);
        for stored in &listed {
            let name = bare(stored);
            if registry().get(&name).is_some() {
                assert_eq!(to_file(&format!("{name}(1)"), true), format!("{stored}(1)"));
            }
        }
        // And nothing else has one.
        for function in registry().iter() {
            let stored = to_file(&format!("{}(1)", function.name), true);
            // Missing from the list, but XlsxWriter prefixes them.
            let known = matches!(
                function.name,
                "ENCODEURL" | "IMAGE" | "PERCENTOF" | "STOCKHISTORY" | "TRIMRANGE" | "XMATCH"
            ) || listed.iter().any(|name| bare(name) == function.name);
            if stored.starts_with(FUNCTION) && !known {
                panic!("{stored} is not in Microsoft's list");
            }
        }
    }

    #[test]
    fn functions_and_their_names() {
        both_ways("=XLOOKUP(A1,B:B,C:C)", "=_xlfn.XLOOKUP(A1,B:B,C:C)");
        both_ways(
            "=SUM(SORT(FILTER(A:A,B:B>1)))",
            "=SUM(_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A:A,B:B>1)))",
        );
        both_ways(
            "=LET(x,1,y,x+1,x*y)",
            "=_xlfn.LET(_xlpm.x,1,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)",
        );
        both_ways(
            "=LET(f, LAMBDA(a,a^2), f(3))",
            "=_xlfn.LET(_xlpm.f, _xlfn.LAMBDA(_xlpm.a,_xlpm.a^2), _xlpm.f(3))",
        );
        // A name means something else before LET defines it and after LET ends.
        assert_eq!(
            to_file("LET(x,x+1,x)+x", true),
            "_xlfn.LET(_xlpm.x,x+1,_xlpm.x)+x"
        );
        assert_eq!(to_file("x+Margin(1)", true), "x+Margin(1)");
    }

    #[test]
    fn text_and_sheet_names_are_left_alone() {
        both_ways(
            "=IF(A1=\"IFS(\"\"x\"\")\",'It''s LET(x)'!A1,#N/A)",
            "=IF(A1=\"IFS(\"\"x\"\")\",'It''s LET(x)'!A1,#N/A)",
        );
        assert_eq!(
            from_file("=\"_xlfn.IFS\"&_xlfn.IFS(A1,1)"),
            "=\"_xlfn.IFS\"&IFS(A1,1)"
        );
    }

    #[test]
    fn spills_intersections_and_table_rows() {
        both_ways("=SUM(Data!D1#)", "=SUM(_xlfn.ANCHORARRAY(Data!D1))");
        // Excel can't open a file that has these without quotes.
        assert_eq!(
            to_file("=Q1!A1+SUM(Costs!A:A,FY24!B2)", false),
            "='Q1'!A1+SUM(Costs!A:A,'FY24'!B2)"
        );
        assert_eq!(
            to_file("=SUM(Q1:Q4!A1,Jan:Dec!B2)", false),
            "=SUM('Q1:Q4'!A1,Jan:Dec!B2)"
        );
        both_ways("=SUM(@A:A,1)", "=SUM(_xlfn.SINGLE(A:A),1)");
        both_ways("=@INDEX(A:A,2)*2", "=_xlfn.SINGLE(INDEX(A:A,2))*2");
        assert_eq!(
            to_file("=[@Price]*T[@[Unit cost]]", false),
            "=[[#This Row],[Price]]*T[[#This Row],[Unit cost]]"
        );
        assert_eq!(to_file("=SUM(T[@])", false), "=SUM(T[#This Row])");
    }

    #[test]
    fn older_formulas_say_which_cell_they_take() {
        let mark = |formula| mark_intersections(formula, &|name| name == "Sales");
        for (stored, people) in [
            ("=A:A*Sheet2!$B$1:$B$9", "=@A:A*@Sheet2!$B$1:$B$9"),
            ("=VLOOKUP(A:A,Data!A:C,3,0)", "=VLOOKUP(@A:A,Data!A:C,3,0)"),
            ("=IF(Sales>0,Rate,T[Cost])", "=IF(@Sales>0,Rate,@T[Cost])"),
            // These want the range.
            ("=SUM(A:A)", "=SUM(A:A)"),
            (
                "=LOOKUP(2,1/(A1:A9=1),B1:B9)",
                "=LOOKUP(2,1/(A1:A9=1),B1:B9)",
            ),
            ("=A:A 3:3", "=A:A 3:3"),
            ("=A1+B2:B2", "=A1+B2:B2"),
            ("=[1]!Rate(\"x\")", "=[1]!Rate(\"x\")"),
        ] {
            assert_eq!(mark(stored), people);
            assert_eq!(to_file(people, false), stored);
        }
    }

    #[test]
    fn which_formulas_are_array_formulas() {
        let array = |formula: &str| {
            works_on_arrays(&crate::parse_formula(formula).unwrap(), &|name| {
                name == "Sales"
            })
        };
        for formula in [
            "=SUM(IF(A1:A9>0,A1:A9))",
            "=SUM(A1:A9*2)",
            "=A1:A3",
            "=LEN(A1:A3)",
            "=SUM(UNIQUE(A1:A9))",
            "=MATCH(1,(A1:A9=1)*(B1:B9=2),0)",
            "=SUM(Sales*2)",
            "=SUM(LEN(A1:A3))",
            "=LET(x,A1:A3*2,SUM(x))",
        ] {
            assert!(array(formula), "{formula}");
        }
        for formula in [
            "=SUM(A1:A9)",
            "=SUMPRODUCT((A1:A9=1)*B1:B9)",
            "=@A:A*2",
            "=VLOOKUP(A1,B:C,2,FALSE)",
            "=SUMIFS(C:C,A:A,A1)",
            "=SUM(IF(A1>0,B1:B9,C1:C9))",
            "=INDEX(A:A,MATCH(A1,B:B,0))",
            "=SUM(Sales)",
        ] {
            assert!(!array(formula), "{formula}");
        }
    }
}
