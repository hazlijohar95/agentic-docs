//! Criteria for SUMIFS, COUNTIF and the other conditional functions.
//!
//! | Criterion | Matches |
//! |---|---|
//! | `4100`, `"4100"`, `"=4100"` | that number, or text that reads as it |
//! | `">=4100"` | numbers only |
//! | `"cost*"` | text only; `*` and `?` are wildcards and `~` escapes them |
//! | `""` | blank cells and empty text; `"="` only blank cells |
//! | `"<>x"` | everything `"=x"` would not, blanks included |

use std::cmp::Ordering;

use duke_sheets_core::CellError;

use crate::coerce::{number_from_text, plain_number};
use crate::evaluator::FormulaValue;
use crate::search::compare_text;

/// Whether a cell meets a criterion.
#[derive(Debug)]
pub struct CriteriaMatcher(Criterion);

#[derive(Debug)]
enum Criterion {
    Blank,
    BlankOrEmptyText,
    NotBlank,
    Number(Comparison, f64),
    Text(Comparison, String, Pattern),
    Boolean(Comparison, bool),
    Error(CellError),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Comparison {
    Equal,
    NotEqual,
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
}

impl Comparison {
    /// Split a leading operator off a criterion.
    fn split(text: &str) -> (Option<Self>, &str) {
        [
            (">=", Self::GreaterOrEqual),
            ("<=", Self::LessOrEqual),
            ("<>", Self::NotEqual),
            (">", Self::Greater),
            ("<", Self::Less),
            ("=", Self::Equal),
        ]
        .into_iter()
        .find_map(|(sign, comparison)| Some((Some(comparison), text.strip_prefix(sign)?)))
        .unwrap_or((None, text))
    }

    fn accepts(self, order: Ordering) -> bool {
        match self {
            Self::Equal => order.is_eq(),
            Self::NotEqual => order.is_ne(),
            Self::Less => order.is_lt(),
            Self::LessOrEqual => order.is_le(),
            Self::Greater => order.is_gt(),
            Self::GreaterOrEqual => order.is_ge(),
        }
    }
}

/// What an equality criterion looks for, and what a cell can be found by.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) enum MatchKey {
    Number(u64),
    Text(String),
}

impl MatchKey {
    /// The key a cell is filed under, if an equality criterion could match it.
    pub(crate) fn of(value: &FormulaValue) -> Option<Self> {
        match value {
            FormulaValue::Number(number) => Some(Self::number(*number)),
            FormulaValue::String(text) => Some(match plain_number(text) {
                Some(number) => Self::number(number),
                None => Self::Text(text.to_lowercase()),
            }),
            _ => None,
        }
    }

    fn number(number: f64) -> Self {
        Self::Number(fifteen_digits(number).to_bits())
    }
}

/// The value to the 15 significant digits Excel compares, so `0.1+0.2` equals `0.3`.
fn fifteen_digits(number: f64) -> f64 {
    if number == 0.0 || !number.is_finite() {
        return if number == 0.0 { 0.0 } else { number };
    }
    if number.fract() == 0.0 && number.abs() < 1e15 {
        return number;
    }
    let digits = 14 - number.abs().log10().floor() as i32;
    if !(-290..=290).contains(&digits) {
        return number;
    }
    let scale = 10f64.powi(digits.abs());
    if digits >= 0 {
        (number * scale).round() / scale
    } else {
        (number / scale).round() * scale
    }
}

impl CriteriaMatcher {
    /// Read a criterion from the value of its argument.
    pub fn new(criteria: &FormulaValue) -> Self {
        Self(match criteria {
            FormulaValue::Number(number) => {
                Criterion::Number(Comparison::Equal, fifteen_digits(*number))
            }
            FormulaValue::Boolean(boolean) => Criterion::Boolean(Comparison::Equal, *boolean),
            FormulaValue::String(text) => Self::parse(text),
            FormulaValue::Error(error) => Criterion::Error(*error),
            // A reference to a blank cell counts as zero.
            _ => Criterion::Number(Comparison::Equal, 0.0),
        })
    }

    /// Read a criterion of a database function, where plain text stands for its beginning.
    pub(crate) fn beginning_with(text: &str) -> Self {
        match Self::parse(text) {
            Criterion::Text(Comparison::Equal, wanted, _) if !text.starts_with('=') => Self(
                Criterion::Text(Comparison::Equal, wanted, Pattern::new(&format!("{text}*"))),
            ),
            criterion => Self(criterion),
        }
    }

    fn parse(text: &str) -> Criterion {
        let (operator, operand) = Comparison::split(text);
        let comparison = operator.unwrap_or(Comparison::Equal);
        if operand.is_empty() {
            return match operator {
                None => Criterion::BlankOrEmptyText,
                Some(Comparison::Equal) => Criterion::Blank,
                Some(Comparison::NotEqual) => Criterion::NotBlank,
                Some(_) => Criterion::Text(comparison, String::new(), Pattern::new("")),
            };
        }
        if let Some(number) = number_from_text(operand) {
            return Criterion::Number(comparison, fifteen_digits(number));
        }
        if operand.eq_ignore_ascii_case("true") || operand.eq_ignore_ascii_case("false") {
            return Criterion::Boolean(comparison, operand.eq_ignore_ascii_case("true"));
        }
        match (comparison, CellError::parse(operand)) {
            (Comparison::Equal, Some(error)) => Criterion::Error(error),
            _ => Criterion::Text(comparison, operand.to_lowercase(), Pattern::new(operand)),
        }
    }

    /// Check if a value matches the criteria
    pub fn matches(&self, value: &FormulaValue) -> bool {
        match (&self.0, value) {
            (Criterion::Blank, _) => matches!(value, FormulaValue::Empty),
            (Criterion::NotBlank, _) => !matches!(value, FormulaValue::Empty),
            (Criterion::BlankOrEmptyText, FormulaValue::String(text)) => text.is_empty(),
            (Criterion::BlankOrEmptyText, _) => matches!(value, FormulaValue::Empty),

            (Criterion::Number(comparison, wanted), FormulaValue::Number(number)) => {
                fifteen_digits(*number)
                    .partial_cmp(wanted)
                    .is_some_and(|order| comparison.accepts(order))
            }
            (Criterion::Number(Comparison::Equal, wanted), FormulaValue::String(text)) => {
                plain_number(text).is_some_and(|number| fifteen_digits(number) == *wanted)
            }

            (Criterion::Text(Comparison::Equal, _, pattern), FormulaValue::String(text)) => {
                pattern.matches(text)
            }
            (Criterion::Text(Comparison::NotEqual, _, pattern), FormulaValue::String(text)) => {
                !pattern.matches(text)
            }
            (Criterion::Text(comparison, wanted, _), FormulaValue::String(text)) => {
                comparison.accepts(compare_text(text, wanted))
            }

            (Criterion::Boolean(comparison, wanted), FormulaValue::Boolean(boolean)) => {
                comparison.accepts(boolean.cmp(wanted))
            }
            (Criterion::Error(wanted), FormulaValue::Error(error)) => wanted == error,

            // A value of another type is never equal, so it is always "not equal".
            (
                Criterion::Number(comparison, _)
                | Criterion::Text(comparison, ..)
                | Criterion::Boolean(comparison, _),
                _,
            ) => *comparison == Comparison::NotEqual,
            (Criterion::Error(_), _) => false,
        }
    }

    /// The key to look cells up by, when the criterion is a plain equality.
    pub(crate) fn key(&self) -> Option<MatchKey> {
        match &self.0 {
            Criterion::Number(Comparison::Equal, number) => Some(MatchKey::number(*number)),
            Criterion::Text(Comparison::Equal, _, pattern) => {
                pattern.literal.clone().map(MatchKey::Text)
            }
            _ => None,
        }
    }
}

/// Text with `*` for any characters, `?` for one, and `~` before a literal `*`, `?` or `~`.
#[derive(Debug)]
pub(crate) struct Pattern {
    literal: Option<String>,
    parts: Vec<Part>,
}

#[derive(Debug, PartialEq)]
enum Part {
    Character(char),
    AnyOne,
    AnyRun,
}

impl Pattern {
    pub(crate) fn new(text: &str) -> Self {
        let mut parts = Vec::new();
        let lower = text.to_lowercase();
        let mut chars = lower.chars().peekable();
        while let Some(next) = chars.next() {
            parts.push(match next {
                '*' => Part::AnyRun,
                '?' => Part::AnyOne,
                '~' => Part::Character(
                    chars
                        .next_if(|c| matches!(c, '*' | '?' | '~'))
                        .unwrap_or('~'),
                ),
                character => Part::Character(character),
            });
        }
        let literal = parts
            .iter()
            .map(|part| match part {
                Part::Character(character) => Some(*character),
                _ => None,
            })
            .collect();
        Self { literal, parts }
    }

    /// Whether the text uses a wildcard or an escape.
    pub(crate) fn has_wildcard_syntax(text: &str) -> bool {
        text.contains(['*', '?', '~'])
    }

    /// Whether the whole of `text` fits, ignoring case.
    pub(crate) fn matches(&self, text: &str) -> bool {
        if let Some(literal) = &self.literal {
            return compare_text(text, literal).is_eq();
        }
        let text: Vec<char> = text.to_lowercase().chars().collect();
        let (mut part, mut at) = (0, 0);
        // Where to resume if the latest `*` has to swallow one more character.
        let mut retry: Option<(usize, usize)> = None;
        while at < text.len() {
            match self.parts.get(part) {
                Some(Part::AnyRun) => {
                    retry = Some((part + 1, at));
                    part += 1;
                }
                Some(Part::AnyOne) => {
                    part += 1;
                    at += 1;
                }
                Some(Part::Character(character)) if *character == text[at] => {
                    part += 1;
                    at += 1;
                }
                _ => match &mut retry {
                    Some((resume, from)) => {
                        *from += 1;
                        part = *resume;
                        at = *from;
                    }
                    None => return false,
                },
            }
        }
        self.parts[part..].iter().all(|part| *part == Part::AnyRun)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_number_criteria() {
        let matcher = CriteriaMatcher::new(&FormulaValue::Number(5.0));
        assert!(matcher.matches(&FormulaValue::Number(5.0)));
        assert!(!matcher.matches(&FormulaValue::Number(4.0)));
        // Codes are often stored as text, and Excel matches them.
        assert!(matcher.matches(&FormulaValue::String("5".into())));
        assert!(!matcher.matches(&FormulaValue::Boolean(true)));
    }

    #[test]
    fn test_comparison_criteria() {
        // Greater than
        let matcher = CriteriaMatcher::new(&FormulaValue::String(">5".into()));
        assert!(matcher.matches(&FormulaValue::Number(6.0)));
        assert!(!matcher.matches(&FormulaValue::Number(5.0)));
        assert!(!matcher.matches(&FormulaValue::Number(4.0)));

        // Greater than or equal
        let matcher = CriteriaMatcher::new(&FormulaValue::String(">=5".into()));
        assert!(matcher.matches(&FormulaValue::Number(6.0)));
        assert!(matcher.matches(&FormulaValue::Number(5.0)));
        assert!(!matcher.matches(&FormulaValue::Number(4.0)));

        // Less than
        let matcher = CriteriaMatcher::new(&FormulaValue::String("<5".into()));
        assert!(!matcher.matches(&FormulaValue::Number(6.0)));
        assert!(!matcher.matches(&FormulaValue::Number(5.0)));
        assert!(matcher.matches(&FormulaValue::Number(4.0)));

        // Less than or equal
        let matcher = CriteriaMatcher::new(&FormulaValue::String("<=5".into()));
        assert!(!matcher.matches(&FormulaValue::Number(6.0)));
        assert!(matcher.matches(&FormulaValue::Number(5.0)));
        assert!(matcher.matches(&FormulaValue::Number(4.0)));

        // Not equal
        let matcher = CriteriaMatcher::new(&FormulaValue::String("<>5".into()));
        assert!(matcher.matches(&FormulaValue::Number(6.0)));
        assert!(!matcher.matches(&FormulaValue::Number(5.0)));
        assert!(matcher.matches(&FormulaValue::Number(4.0)));

        // Equal
        let matcher = CriteriaMatcher::new(&FormulaValue::String("=5".into()));
        assert!(!matcher.matches(&FormulaValue::Number(6.0)));
        assert!(matcher.matches(&FormulaValue::Number(5.0)));
        assert!(!matcher.matches(&FormulaValue::Number(4.0)));

        let matcher = CriteriaMatcher::new(&FormulaValue::String("<>fruit".into()));
        assert!(matcher.matches(&FormulaValue::String("veg".into())));
        assert!(!matcher.matches(&FormulaValue::String("fruit".into())));
    }

    #[test]
    fn test_text_criteria() {
        // Case insensitive
        let matcher = CriteriaMatcher::new(&FormulaValue::String("apple".into()));
        assert!(matcher.matches(&FormulaValue::String("apple".into())));
        assert!(matcher.matches(&FormulaValue::String("APPLE".into())));
        assert!(matcher.matches(&FormulaValue::String("Apple".into())));
        assert!(!matcher.matches(&FormulaValue::String("banana".into())));
    }

    #[test]
    fn test_wildcard_criteria() {
        // Asterisk wildcard
        let matcher = CriteriaMatcher::new(&FormulaValue::String("a*".into()));
        assert!(matcher.matches(&FormulaValue::String("apple".into())));
        assert!(matcher.matches(&FormulaValue::String("a".into())));
        assert!(!matcher.matches(&FormulaValue::String("banana".into())));

        // Asterisk in middle
        let matcher = CriteriaMatcher::new(&FormulaValue::String("a*e".into()));
        assert!(matcher.matches(&FormulaValue::String("apple".into())));
        assert!(matcher.matches(&FormulaValue::String("ae".into())));
        assert!(!matcher.matches(&FormulaValue::String("apples".into())));

        // Question mark wildcard
        let matcher = CriteriaMatcher::new(&FormulaValue::String("a?ple".into()));
        assert!(matcher.matches(&FormulaValue::String("apple".into())));
        assert!(!matcher.matches(&FormulaValue::String("aple".into())));
        assert!(!matcher.matches(&FormulaValue::String("axxple".into())));

        // Combined wildcards
        let matcher = CriteriaMatcher::new(&FormulaValue::String("a?p*".into()));
        assert!(matcher.matches(&FormulaValue::String("apple".into())));
        assert!(matcher.matches(&FormulaValue::String("app".into())));
        assert!(!matcher.matches(&FormulaValue::String("ap".into())));
    }

    #[test]
    fn test_empty_criteria() {
        let matcher = CriteriaMatcher::new(&FormulaValue::String("".into()));
        assert!(matcher.matches(&FormulaValue::Empty));
        assert!(matcher.matches(&FormulaValue::String("".into())));
        assert!(!matcher.matches(&FormulaValue::String("text".into())));
        assert!(!matcher.matches(&FormulaValue::Number(0.0)));
    }

    #[test]
    fn criteria_follow_the_type_of_the_cell() {
        let text = |text: &str| FormulaValue::String(text.into());
        let matches = |criterion: FormulaValue, value: &FormulaValue| {
            CriteriaMatcher::new(&criterion).matches(value)
        };
        // Order comparisons see numbers only, never text that looks like one.
        assert!(!matches(text(">=4100"), &text("4100")));
        assert!(matches(text(">=4100"), &FormulaValue::Number(4100.0)));
        // Wildcards see text only.
        assert!(!matches(text("4*"), &FormulaValue::Number(4100.0)));
        assert!(!matches(text("*"), &FormulaValue::Empty));
        assert!(matches(text("a~*"), &text("A*")));
        assert!(!matches(text("a~*"), &text("ab")));
        // "=" is truly blank, "" also accepts empty text, "<>" is anything but blank.
        assert!(!matches(text("="), &text("")));
        assert!(matches(text("="), &FormulaValue::Empty));
        assert!(matches(text("<>"), &text("")));
        assert!(!matches(text("<>"), &FormulaValue::Empty));
        // Booleans, dates and errors.
        assert!(matches(text("TRUE"), &FormulaValue::Boolean(true)));
        assert!(!matches(
            FormulaValue::Number(1.0),
            &FormulaValue::Boolean(true)
        ));
        assert!(matches(
            text(">=2026-03-31"),
            &FormulaValue::Number(46112.0)
        ));
        assert!(matches(text("#N/A"), &FormulaValue::Error(CellError::Na)));
        // Equal to the 15 digits Excel keeps.
        assert!(matches(
            FormulaValue::Number(0.3),
            &FormulaValue::Number(0.1 + 0.2)
        ));
    }
}
