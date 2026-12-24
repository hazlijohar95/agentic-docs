//! How text becomes a number, wherever Excel lets it.

use chrono::{Datelike, NaiveDate};

/// Read text the way Excel does in arithmetic and criteria: `4100`, `1,250.00`,
/// `(12)`, `$5`, `12.5%`, or a date.
pub(crate) fn number_from_text(text: &str) -> Option<f64> {
    plain_number(text).or_else(|| clock(text)).or_else(|| {
        let (date, time) = date_and_time(text)?;
        Some(serial_1900(date) + time)
    })
}

/// `3:43 PM`, `15:43:09` or either after a date, as a part of a day.
pub(crate) fn time_from_text(text: &str) -> Option<f64> {
    clock(text).or_else(|| Some(date_and_time(text)?.1))
}

/// A date and the part of a day after it, if any: `31-Mar-2026 6:00 PM`.
pub(crate) fn date_and_time(text: &str) -> Option<(NaiveDate, f64)> {
    let text = text.trim();
    if let Some(date) = date_from_text(text) {
        return Some((date, 0.0));
    }
    let (date, time) = text.split_at(
        text[..text.find(':')?]
            .trim_end_matches(|c: char| c.is_ascii_digit())
            .len(),
    );
    Some((date_from_text(date.trim_end())?, clock(time)?))
}

fn clock(text: &str) -> Option<f64> {
    let upper = text.trim().to_uppercase();
    let half = upper
        .strip_suffix("AM")
        .map(|rest| (rest, 0.0))
        .or_else(|| upper.strip_suffix("PM").map(|rest| (rest, 12.0)));
    let digits = half.map_or(upper.as_str(), |(rest, _)| rest).trim();
    let parts: Vec<&str> = digits.split(':').collect();
    if parts.len() > 3 || (parts.len() == 1 && half.is_none()) {
        return None;
    }
    let mut numbers = [0.0; 3];
    for (index, part) in parts.iter().enumerate() {
        let (whole, fraction) = part.split_once('.').unwrap_or((part, "0"));
        let is_digits =
            |text: &str| !text.is_empty() && text.bytes().all(|byte| byte.is_ascii_digit());
        if !is_digits(whole) || !is_digits(fraction) || (index < 2 && part.contains('.')) {
            return None;
        }
        numbers[index] = part.parse().ok()?;
    }
    let [mut hours, minutes, seconds] = numbers;
    if minutes >= 60.0 || seconds >= 60.0 || hours >= 10_000.0 {
        return None;
    }
    if let Some((_, half)) = half {
        if !(1.0..=12.0).contains(&hours) {
            return None;
        }
        hours = hours % 12.0 + half;
    }
    Some((hours * 3600.0 + minutes * 60.0 + seconds) / 86400.0)
}

/// As [`number_from_text`], without dates.
pub(crate) fn plain_number(text: &str) -> Option<f64> {
    let text = text.trim();
    if let Some(inner) = text
        .strip_prefix('(')
        .and_then(|rest| rest.strip_suffix(')'))
    {
        return unsigned(inner).map(|number| -number);
    }
    match text.as_bytes().first()? {
        b'-' => unsigned(&text[1..]).map(|number| -number),
        b'+' => unsigned(&text[1..]),
        _ => unsigned(text),
    }
}

fn unsigned(text: &str) -> Option<f64> {
    let text = text.trim();
    let text = text.strip_prefix('$').unwrap_or(text).trim_start();
    if let Some(percent) = text.strip_suffix('%') {
        return decimal(percent.trim_end()).map(|number| number / 100.0);
    }
    decimal(text)
}

/// Digits with an optional fraction, exponent and thousands separators. Rust's own
/// parser also accepts `inf`, `nan` and signs, which are not numbers in a sheet.
fn decimal(text: &str) -> Option<f64> {
    let bytes = text.as_bytes();
    let first = *bytes.first()?;
    if !(first.is_ascii_digit() || first == b'.') {
        return None;
    }
    let allowed = |byte: &u8| {
        byte.is_ascii_digit() || matches!(byte, b'.' | b',' | b'e' | b'E' | b'+' | b'-')
    };
    if !bytes.iter().all(allowed) {
        return None;
    }
    if !text.contains(',') {
        return text.parse().ok();
    }
    let whole = text.split(['.', 'e', 'E']).next()?;
    let mut groups = whole.split(',');
    let leading = groups.next()?;
    let grouped = (1..=3).contains(&leading.len()) && groups.all(|group| group.len() == 3);
    (grouped && !text[whole.len()..].contains(','))
        .then(|| text.replace(',', "").parse().ok())
        .flatten()
}

/// The date formats DATEVALUE accepts.
pub(crate) fn date_from_text(text: &str) -> Option<NaiveDate> {
    if !text.as_bytes().first()?.is_ascii_alphanumeric() {
        return None;
    }
    [
        "%m/%d/%Y",
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%d-%B-%y",
        "%d-%B-%Y",
        "%d %B %Y",
        "%B %d, %Y",
    ]
    .iter()
    .find_map(|format| NaiveDate::parse_from_str(text, format).ok())
    .filter(|date| date.year() >= 1900)
}

fn serial_1900(date: NaiveDate) -> f64 {
    let days = NaiveDate::from_ymd_opt(1899, 12, 31).map_or(0, |epoch| (date - epoch).num_days());
    // Excel counts 29 February 1900, which never existed.
    (if days >= 60 { days + 1 } else { days }) as f64
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_what_excel_reads() {
        for (text, number) in [
            ("4100", 4100.0),
            (" 5 ", 5.0),
            ("1,250.50", 1250.5),
            ("(12)", -12.0),
            ("-$1,000", -1000.0),
            ("12.5%", 0.125),
            ("1e3", 1000.0),
            (".5", 0.5),
            ("2026-03-31", 46112.0),
            ("1/1/1900", 1.0),
            ("12:00", 0.5),
            ("6:00:00 pm", 0.75),
            ("12:30 AM", 30.0 / 1440.0),
            ("36:00", 1.5),
            ("2026-03-31 06:00", 46112.25),
            ("31-MARCH-2026 6:00 PM", 46112.75),
            ("31 Mar 2026", 46112.0),
            ("March 31, 2026", 46112.0),
        ] {
            assert_eq!(number_from_text(text), Some(number), "{text}");
        }
    }

    #[test]
    fn rejects_what_only_looks_numeric() {
        for text in [
            "",
            "nan",
            "inf",
            "infinity",
            "1,25",
            "12,3456",
            "--5",
            "4100a",
            "1.2.3",
            "(",
            "%",
            "12:60",
            "13:00 PM",
            "1:2:3:4",
            "PM",
            "5 6",
            "2026-03-31 x",
        ] {
            assert_eq!(number_from_text(text), None, "{text}");
        }
    }
}
