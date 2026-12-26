//! Characters a workbook writes as `_xHHHH_`.

use std::borrow::Cow;

use crate::decode::normalize_line_endings;

/// The text of an `ST_Xstring` (ECMA-376 Part 1, 22.9.2.19): `_xHHHH_` is the UTF-16 code unit
/// HHHH, which is how a character XML cannot hold is written, and a carriage return; an underscore
/// that would begin one is itself written `_x005F_`. Two units of a surrogate pair are one
/// character. Line ends are LF, as in all text here.
///
/// A control character other than a tab or a line end shows nothing in a cell and is left out; half
/// of a surrogate pair stands for no character, and stays as it is written.
pub(crate) fn decode_xstring(written: &str) -> String {
    let mut text = String::with_capacity(written.len());
    let mut rest = written;
    while let Some(at) = rest.find("_x") {
        text.push_str(&rest[..at]);
        rest = &rest[at..];
        let (decoded, length) = match unit_at(rest) {
            Some(high @ 0xD800..=0xDBFF) => {
                let low = rest.get(ESCAPE..).and_then(unit_at).unwrap_or(0);
                match char::decode_utf16([high, low]).next() {
                    Some(Ok(c)) => (Some(c), 2 * ESCAPE),
                    _ => (None, 0),
                }
            }
            Some(unit) => match char::from_u32(unit.into()) {
                Some(c) => (Some(c), ESCAPE),
                None => (None, 0),
            },
            None => (None, 0),
        };
        match decoded {
            Some(c) if c.is_control() && !matches!(c, '\t' | '\n' | '\r') => {}
            Some(c) => text.push(c),
            None => text.push('_'),
        }
        rest = &rest[length.max(1)..];
    }
    text.push_str(rest);
    normalize_line_endings(Cow::Owned(text)).into_owned()
}

/// The length of `_xHHHH_`.
const ESCAPE: usize = 7;

/// The code unit an escape at the start of `text` stands for.
fn unit_at(text: &str) -> Option<u16> {
    let digits = text.get(..ESCAPE)?.strip_prefix("_x")?.strip_suffix('_')?;
    if !digits.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    u16::from_str_radix(digits, 16).ok()
}

#[cfg(test)]
mod tests {
    use super::decode_xstring;

    #[test]
    fn an_escaped_character_is_the_character() {
        for (written, text) in [
            ("one_x000D_\ntwo", "one\ntwo"),
            ("one_x000D_two", "one\ntwo"),
            ("one_x000d__x000a_two", "one\ntwo"),
            ("a_x0009_b", "a\tb"),
            ("as written _x005F_x000D_", "as written _x000D_"),
            ("_xD83D__xDE00_!", "😀!"),
            ("a_x0007_b_x0000_", "ab"),
            ("_xAC00_나", "가나"),
        ] {
            assert_eq!(decode_xstring(written), text, "{written}");
        }
    }

    #[test]
    fn what_is_no_escape_stays() {
        for text in [
            "",
            "_x",
            "_x00",
            "_x000D",
            "_x00G0_",
            "_x+00D_",
            "_X000D_",
            "max_x_y",
            "_x가나다_",
            "_xD83D_ alone",
            "_xDE00_",
        ] {
            assert_eq!(decode_xstring(text), text);
        }
    }
}
