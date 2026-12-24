//! Characters XML can't hold are written as `_xHHHH_`: a carriage return is `_x000D_`,
//! and an underscore that would start such a sequence by accident is `_x005F_`.

use std::borrow::Cow;

/// The character that `text` starts with if it starts with an escape.
fn escaped(text: &str) -> Option<char> {
    let digits = text.strip_prefix("_x")?.get(..4)?;
    if !text[6..].starts_with('_') || !digits.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return None;
    }
    char::from_u32(u32::from_str_radix(digits, 16).ok()?)
}

pub(crate) fn from_file(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find("_x") {
        out.push_str(&rest[..at]);
        rest = &rest[at..];
        match escaped(rest) {
            Some(character) => {
                out.push(character);
                rest = &rest[7..];
            }
            None => {
                out.push_str("_x");
                rest = &rest[2..];
            }
        }
    }
    out + rest
}

pub(crate) fn to_file(text: &str) -> Cow<'_, str> {
    escape(text, |c| c < ' ' && !matches!(c, '\t' | '\n'))
}

/// For an attribute, where XML would also turn a line break or a tab into a space.
pub(crate) fn to_attribute(text: &str) -> Cow<'_, str> {
    escape(text, |c| c < ' ')
}

fn escape(text: &str, needs_escape: fn(char) -> bool) -> Cow<'_, str> {
    if !text.contains("_x") && !text.contains(needs_escape) {
        return Cow::Borrowed(text);
    }
    let mut out = String::with_capacity(text.len() + 6);
    for (at, c) in text.char_indices() {
        if needs_escape(c) || (c == '_' && escaped(&text[at..]).is_some()) {
            out.push_str(&format!("_x{:04x}_", c as u32));
        } else {
            out.push(c);
        }
    }
    Cow::Owned(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn any_text_survives() {
        for text in [
            "",
            "tax_xl",
            "new_x's",
            "_x",
            "_x00",
            "a_x0041_b",
            "_x005F_x0041_",
            "a\rb\u{1}",
            "_xé000_",
            "line\n\t_x000D",
        ] {
            assert_eq!(from_file(&to_file(text)), text, "{text:?}");
            assert_eq!(from_file(&to_attribute(text)), text, "{text:?}");
        }
        assert_eq!(to_file("a\rb _x000D_"), "a_x000d_b _x005f_x000D_");
        assert_eq!(to_attribute("Amount\n(USD)"), "Amount_x000a_(USD)");
        assert_eq!(from_file("hello_x000d_world"), "hello\rworld");
    }
}
