//! Symbol-font characters: Word stores a character set in a symbol font as a private-use code
//! (`U+F000` + the font's own code) beside the font's name -- `sprmCSymbol`, `w:sym`, the text
//! of a bullet. For the Symbol font the code is in Adobe's Symbol encoding, which has a
//! published Unicode mapping; for Wingdings the marks used as bullets, check boxes and arrows
//! are mapped to the characters Unicode has for them. Monotype Sorts and ITC Zapf Dingbats share
//! one encoding, which Unicode's Dingbats block follows. Any other code stays as Word stores it.

/// The character a symbol-font code stands for.
pub(crate) fn resolve(font: Option<&str>, xchar: u16) -> Option<char> {
    let code = match xchar {
        0xF000..=0xF0FF => (xchar & 0xFF) as u8,
        // Not a private-use code: the character itself.
        _ => return char::from_u32(xchar as u32),
    };
    font.and_then(|font| mapped(font, code))
        .or_else(|| char::from_u32(xchar as u32))
}

/// A bullet's character: in a symbol font, the one its code stands for -- whether the code is
/// stored as private use or as the plain character of the same value -- else the character.
/// `None` for a symbol-font code with no known character.
pub(crate) fn resolve_bullet(font: Option<&str>, c: char) -> Option<char> {
    let code = match c as u32 {
        code @ 0xF000..=0xF0FF => (code & 0xFF) as u8,
        code @ 0x20..=0xFF if font.is_some_and(is_symbol_font) => code as u8,
        // Any other private-use character has no meaning outside its font.
        0xE000..=0xF8FF => return None,
        _ => return Some(c),
    };
    mapped(font?, code)
}

fn is_symbol_font(font: &str) -> bool {
    [
        "Symbol",
        "Wingdings",
        "Wingdings 2",
        "Wingdings 3",
        "Webdings",
    ]
    .iter()
    .any(|name| font.eq_ignore_ascii_case(name))
        || is_dingbats(font)
}

/// The names a font in the Zapf Dingbats encoding goes by.
fn is_dingbats(font: &str) -> bool {
    [
        "Monotype Sorts",
        "ZapfDingbats",
        "Zapf Dingbats",
        "ITC Zapf Dingbats",
    ]
    .iter()
    .any(|name| font.eq_ignore_ascii_case(name))
}

/// The Zapf Dingbats encoding: Unicode's Dingbats block keeps its order, and leaves a gap for
/// each mark that was encoded elsewhere already.
fn dingbat(code: u8) -> Option<char> {
    let c = u32::from(code);
    char::from_u32(match code {
        0x20 => 0x20,
        0x25 => 0x260E,
        0x2A => 0x261B,
        0x2B => 0x261E,
        0x48 => 0x2605,
        0x6C => 0x25CF,
        0x6E => 0x25A0,
        0x73 => 0x25B2,
        0x74 => 0x25BC,
        0x75 => 0x25C6,
        0x77 => 0x25D7,
        0x21..=0x7E => 0x2700 + (c - 0x20),
        0xA1..=0xA7 => 0x2761 + (c - 0xA1),
        0xA8 => 0x2663,
        0xA9 => 0x2666,
        0xAA => 0x2665,
        0xAB => 0x2660,
        0xAC..=0xB5 => 0x2460 + (c - 0xAC),
        0xB6..=0xD4 => 0x2776 + (c - 0xB6),
        0xD5 => 0x2192,
        0xD6 => 0x2194,
        0xD7 => 0x2195,
        0xD8..=0xEF | 0xF1..=0xFE => 0x2798 + (c - 0xD8),
        _ => return None,
    })
}

/// The Unicode character of `code` in a symbol font whose encoding is known.
fn mapped(font: &str, code: u8) -> Option<char> {
    if font.eq_ignore_ascii_case("Symbol") {
        return char::from_u32(SYMBOL_UNICODE[code as usize]).filter(|&c| c != '\0');
    }
    if is_dingbats(font) {
        return dingbat(code);
    }
    if !font.eq_ignore_ascii_case("Wingdings") {
        return None;
    }
    Some(match code {
        0x20 => ' ',
        0x6C => '●',
        0x6D => '❍',
        0x6E => '■',
        0x6F => '□',
        0x71 => '❑',
        0x72 => '❒',
        0x74 => '⧫',
        0x75 => '◆',
        0x76 => '❖',
        0x78 => '⌧',
        0x80 => '⓪',
        0x81..=0x8A => return char::from_u32(0x2460 + u32::from(code - 0x81)),
        0x8B => '⓿',
        0x8C..=0x95 => return char::from_u32(0x2776 + u32::from(code - 0x8C)),
        0x9E => '·',
        0x9F => '•',
        0xA1 => '○',
        0xA4 => '◉',
        0xA5 => '◎',
        0xA7 => '▪',
        0xA8 => '◻',
        0xAB => '★',
        0xD8 => '➢',
        0xDF => '←',
        0xE0 => '→',
        0xE1 => '↑',
        0xE2 => '↓',
        0xE8 => '➔',
        0xEF => '⇦',
        0xF0 => '⇨',
        0xF1 => '⇧',
        0xF2 => '⇩',
        0xFB => '✗',
        0xFC => '✓',
        0xFD => '☒',
        0xFE => '☑',
        _ => return None,
    })
}

/// Adobe's Symbol encoding, code -> Unicode scalar value (0 = unmapped). From the Unicode
/// Consortium's Adobe vendor mapping (`VENDORS/ADOBE/symbol.txt`), Copyright (c) 1991-2011
/// Unicode, Inc., which grants the right to use it in products supporting the Unicode
/// Standard.
static SYMBOL_UNICODE: [u32; 256] = [
    0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0020, 0x0021, 0x2200, 0x0023,
    0x2203, 0x0025, 0x0026, 0x220B, 0x0028, 0x0029, 0x2217, 0x002B, 0x002C, 0x2212, 0x002E, 0x002F,
    0x0030, 0x0031, 0x0032, 0x0033, 0x0034, 0x0035, 0x0036, 0x0037, 0x0038, 0x0039, 0x003A, 0x003B,
    0x003C, 0x003D, 0x003E, 0x003F, 0x2245, 0x0391, 0x0392, 0x03A7, 0x0394, 0x0395, 0x03A6, 0x0393,
    0x0397, 0x0399, 0x03D1, 0x039A, 0x039B, 0x039C, 0x039D, 0x039F, 0x03A0, 0x0398, 0x03A1, 0x03A3,
    0x03A4, 0x03A5, 0x03C2, 0x03A9, 0x039E, 0x03A8, 0x0396, 0x005B, 0x2234, 0x005D, 0x22A5, 0x005F,
    0x0000, 0x03B1, 0x03B2, 0x03C7, 0x03B4, 0x03B5, 0x03C6, 0x03B3, 0x03B7, 0x03B9, 0x03D5, 0x03BA,
    0x03BB, 0x00B5, 0x03BD, 0x03BF, 0x03C0, 0x03B8, 0x03C1, 0x03C3, 0x03C4, 0x03C5, 0x03D6, 0x03C9,
    0x03BE, 0x03C8, 0x03B6, 0x007B, 0x007C, 0x007D, 0x223C, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x0000, 0x0000, 0x0000, 0x20AC, 0x03D2, 0x2032, 0x2264, 0x2044, 0x221E, 0x0192, 0x2663,
    0x2666, 0x2665, 0x2660, 0x2194, 0x2190, 0x2191, 0x2192, 0x2193, 0x00B0, 0x00B1, 0x2033, 0x2265,
    0x00D7, 0x221D, 0x2202, 0x2022, 0x00F7, 0x2260, 0x2261, 0x2248, 0x2026, 0x0000, 0x0000, 0x21B5,
    0x2135, 0x2111, 0x211C, 0x2118, 0x2297, 0x2295, 0x2205, 0x2229, 0x222A, 0x2283, 0x2287, 0x2284,
    0x2282, 0x2286, 0x2208, 0x2209, 0x2220, 0x2207, 0x0000, 0x0000, 0x0000, 0x220F, 0x221A, 0x22C5,
    0x00AC, 0x2227, 0x2228, 0x21D4, 0x21D0, 0x21D1, 0x21D2, 0x21D3, 0x25CA, 0x2329, 0x0000, 0x0000,
    0x0000, 0x2211, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x232A, 0x222B, 0x2320, 0x0000, 0x2321, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000, 0x0000,
    0x0000, 0x0000, 0x0000, 0x0000,
];

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn symbol_font_codes_map_through_the_symbol_encoding() {
        assert_eq!(resolve(Some("Symbol"), 0xF061), Some('α'));
        assert_eq!(resolve(Some("symbol"), 0xF028), Some('('));
        assert_eq!(resolve(Some("Symbol"), 0xF0B1), Some('±'));
    }

    #[test]
    fn marks_of_wingdings_are_the_characters_unicode_has_for_them() {
        assert_eq!(resolve(Some("Wingdings"), 0xF0A7), Some('▪'));
        assert_eq!(resolve(Some("Wingdings"), 0xF0FE), Some('☑'));
        assert_eq!(resolve(Some("Wingdings"), 0xF083), Some('③'));
    }

    #[test]
    fn a_bullet_is_read_through_its_font_however_its_code_is_stored() {
        assert_eq!(resolve_bullet(Some("Symbol"), '\u{F0B7}'), Some('•'));
        assert_eq!(resolve_bullet(Some("Wingdings"), 'l'), Some('●'));
        assert_eq!(resolve_bullet(Some("Courier New"), 'o'), Some('o'));
        assert_eq!(resolve_bullet(None, '※'), Some('※'));
        assert_eq!(resolve_bullet(Some("Webdings"), '\u{F061}'), None);
    }

    #[test]
    fn dingbats_codes_map_to_the_dingbats_block() {
        for (code, c) in [
            ('\u{F033}', '✓'),
            ('\u{F06C}', '●'),
            ('\u{F06F}', '❏'),
            ('\u{F0D5}', '→'),
            ('\u{F0D8}', '➘'),
            ('\u{F0FE}', '➾'),
        ] {
            assert_eq!(resolve_bullet(Some("Monotype Sorts"), code), Some(c));
        }
        assert_eq!(resolve_bullet(Some("ZapfDingbats"), '4'), Some('✔'));
        assert_eq!(resolve_bullet(Some("Monotype Sorts"), '\u{F0F0}'), None);
    }

    #[test]
    fn a_code_with_no_known_character_stays_as_word_stores_it() {
        assert_eq!(resolve(Some("Webdings"), 0xF0A7), Some('\u{F0A7}'));
        assert_eq!(resolve(None, 0xF061), Some('\u{F061}'));
        assert_eq!(resolve(Some("Symbol"), 0x00B1), Some('±'));
    }
}
