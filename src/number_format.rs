//! List numbers as text: the number formats of ECMA-376 Part 1 17.18.59 (`ST_NumberFormat`),
//! which the binary Word format names by code (`MSONFC`, [MS-OSHARED] 2.2.1.3).
//!
//! Where Word departs from the standard's text ([MS-OI29500] 2.1.548) this follows Word, since
//! the number wanted is the one a reader of the document sees.

/// `n` in the number format `name` (`decimal`, `upperRoman`, `ganada`, …). `None` for a format
/// this module does not know, or a number the format has no text for: no guess is made.
pub(crate) fn format_number(name: &str, n: u32) -> Option<String> {
    let text = match name {
        // Word shows `dollarText` and `bahtText` as decimal.
        "decimal" | "decimalHalfWidth" | "dollarText" | "bahtText" => n.to_string(),
        "decimalZero" => format!("{n:02}"),
        "decimalFullWidth" | "decimalFullWidth2" => n
            .to_string()
            .chars()
            .filter_map(|c| char::from_u32(c as u32 - '0' as u32 + 0xFF10))
            .collect(),
        "upperRoman" => roman(n)?.to_uppercase(),
        "lowerRoman" => roman(n)?,
        "upperLetter" => letters(n)?.to_uppercase(),
        "lowerLetter" => letters(n)?,
        "ordinal" => {
            let suffix = match (n % 100, n % 10) {
                (11..=13, _) => "th",
                (_, 1) => "st",
                (_, 2) => "nd",
                (_, 3) => "rd",
                _ => "th",
            };
            format!("{n}{suffix}")
        }
        "hex" => format!("{n:X}"),
        "chicago" => repeated("*†‡§", n)?,
        "numberInDash" => format!("- {n} -"),
        "none" => String::new(),
        // Hangul and kana sequences start over after their last character.
        "ganada" => cycled("가나다라마바사아자차카타파하", n)?,
        "chosung" => cycled("ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ", n)?,
        "aiueoFullWidth" => cycled(
            "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン",
            n,
        )?,
        "koreanDigital" => digits("영일이삼사오육칠팔구", n),
        "koreanDigital2" => digits("零一二三四五六七八九", n),
        "koreanCounting" => counted("일이삼사오육칠팔구", "십백천", n)?,
        "koreanLegal" => native_korean(n)?,
        "ideographDigital" => digits("〇一二三四五六七八九", n),
        "japaneseCounting" | "chineseCounting" | "chineseCountingThousand" | "taiwaneseCounting"
        | "taiwaneseCountingThousand"
            if n < 100 =>
        {
            counted("一二三四五六七八九", "十", n)?
        }
        // Single characters as far as they go, plain decimals after.
        "ideographTraditional" => nth("甲乙丙丁戊己庚辛壬癸", n).unwrap_or_else(|| n.to_string()),
        "ideographZodiac" => nth("子丑寅卯辰巳午未申酉戌亥", n).unwrap_or_else(|| n.to_string()),
        "decimalEnclosedCircle" => enclosed(0x2460, 20, n),
        "decimalEnclosedCircleChinese" => enclosed(0x2460, 10, n),
        "decimalEnclosedParen" => enclosed(0x2474, 20, n),
        "decimalEnclosedFullstop" => enclosed(0x2488, 20, n),
        _ => return None,
    };
    Some(text)
}

/// The format name of a binary `nfc` code.
#[cfg(feature = "doc")]
pub(crate) fn name_of_nfc(nfc: u8) -> Option<&'static str> {
    Some(match nfc {
        0x00 => "decimal",
        0x01 => "upperRoman",
        0x02 => "lowerRoman",
        0x03 => "upperLetter",
        0x04 => "lowerLetter",
        0x05 => "ordinal",
        0x08 => "hex",
        0x09 => "chicago",
        0x0A => "ideographDigital",
        0x0B => "japaneseCounting",
        0x0E => "decimalFullWidth",
        0x0F => "decimalHalfWidth",
        0x12 => "decimalEnclosedCircle",
        0x13 => "decimalFullWidth2",
        0x14 => "aiueoFullWidth",
        0x16 => "decimalZero",
        0x18 => "ganada",
        0x19 => "chosung",
        0x1A => "decimalEnclosedFullstop",
        0x1B => "decimalEnclosedParen",
        0x1C => "decimalEnclosedCircleChinese",
        0x1E => "ideographTraditional",
        0x1F => "ideographZodiac",
        0x21 => "taiwaneseCounting",
        0x23 => "taiwaneseCountingThousand",
        0x25 => "chineseCounting",
        0x27 => "chineseCountingThousand",
        0x29 => "koreanDigital",
        0x2A => "koreanCounting",
        0x2B => "koreanLegal",
        0x2C => "koreanDigital2",
        0x39 => "numberInDash",
        _ => return None,
    })
}

/// The `n`th character of `set` (1-based).
fn nth(set: &str, n: u32) -> Option<String> {
    set.chars()
        .nth((n as usize).checked_sub(1)?)
        .map(String::from)
}

/// The `n`th character of `set`, starting over past its end.
fn cycled(set: &str, n: u32) -> Option<String> {
    let len = set.chars().count() as u32;
    nth(set, n.checked_sub(1)? % len + 1)
}

/// The `n`th character of `set`; each pass through the set writes it once more (a … z, aa, bb).
fn repeated(set: &str, n: u32) -> Option<String> {
    let len = set.chars().count() as u32;
    let passes = n.checked_sub(1)? / len + 1;
    // Word shows nothing after 30 passes or so; a number from a damaged file stays small.
    (passes <= 30).then(|| cycled(set, n).map(|c| c.repeat(passes as usize)))?
}

fn letters(n: u32) -> Option<String> {
    repeated("abcdefghijklmnopqrstuvwxyz", n)
}

fn roman(n: u32) -> Option<String> {
    const NUMERALS: [(u32, &str); 13] = [
        (1000, "m"),
        (900, "cm"),
        (500, "d"),
        (400, "cd"),
        (100, "c"),
        (90, "xc"),
        (50, "l"),
        (40, "xl"),
        (10, "x"),
        (9, "ix"),
        (5, "v"),
        (4, "iv"),
        (1, "i"),
    ];
    if !(1..32_768).contains(&n) {
        return None;
    }
    let mut rest = n;
    let mut out = String::new();
    for (value, numeral) in NUMERALS {
        while rest >= value {
            out.push_str(numeral);
            rest -= value;
        }
    }
    Some(out)
}

/// `n`'s decimal digits, each written as `set`'s character for it (`set` starts with zero).
fn digits(set: &str, n: u32) -> String {
    let set: Vec<char> = set.chars().collect();
    n.to_string()
        .chars()
        .filter_map(|c| set.get(c.to_digit(10)? as usize))
        .collect()
}

/// `n` in a counting system of digits (`ones`, from one) and powers of ten (`tens`, from ten),
/// a leading one unwritten before a power: 십, 십일, 이십, 백.
fn counted(ones: &str, tens: &str, n: u32) -> Option<String> {
    let places = tens.chars().count() as u32;
    if n == 0 || n >= 10u32.pow(places + 1) {
        return None;
    }
    let mut out = String::new();
    for place in (0..=places).rev() {
        let digit = n / 10u32.pow(place) % 10;
        if digit == 0 {
            continue;
        }
        if digit > 1 || place == 0 {
            out.push_str(&nth(ones, digit)?);
        }
        if place > 0 {
            out.push_str(&nth(tens, place)?);
        }
    }
    Some(out)
}

/// Native Korean numbers to ninety-nine; from a hundred Word counts as `koreanCounting` does.
fn native_korean(n: u32) -> Option<String> {
    const ONES: [&str; 10] = [
        "", "하나", "둘", "셋", "넷", "다섯", "여섯", "일곱", "여덟", "아홉",
    ];
    const TENS: [&str; 10] = [
        "", "열", "스물", "서른", "마흔", "쉰", "예순", "일흔", "여든", "아흔",
    ];
    match n {
        0 => None,
        1..=99 => Some(format!(
            "{}{}",
            TENS[n as usize / 10],
            ONES[n as usize % 10]
        )),
        _ => format_number("koreanCounting", n),
    }
}

/// The enclosed character of `n`, in a block starting at `first` and holding `count` of them.
fn enclosed(first: u32, count: u32, n: u32) -> String {
    (1..=count)
        .contains(&n)
        .then(|| char::from_u32(first + n - 1))
        .flatten()
        .map_or_else(|| n.to_string(), String::from)
}

#[cfg(test)]
mod tests {
    use super::format_number;

    #[test]
    fn numbers_are_written_as_their_format_shows_them() {
        for (format, n, shown) in [
            ("decimal", 12, "12"),
            ("decimalZero", 3, "03"),
            ("decimalZero", 12, "12"),
            ("upperRoman", 49, "XLIX"),
            ("lowerLetter", 26, "z"),
            ("lowerLetter", 28, "bb"),
            ("ordinal", 11, "11th"),
            ("ordinal", 22, "22nd"),
            ("chicago", 5, "**"),
            ("ganada", 14, "하"),
            ("ganada", 15, "가"),
            ("chosung", 2, "ㄴ"),
            ("koreanDigital", 10, "일영"),
            ("koreanDigital2", 11, "一一"),
            ("ideographTraditional", 2, "乙"),
            ("ideographTraditional", 11, "11"),
            ("koreanCounting", 10, "십"),
            ("koreanCounting", 21, "이십일"),
            ("koreanCounting", 111, "백십일"),
            ("koreanLegal", 3, "셋"),
            ("koreanLegal", 12, "열둘"),
            ("decimalEnclosedCircle", 3, "③"),
            ("decimalEnclosedCircle", 21, "21"),
            ("decimalEnclosedCircleChinese", 11, "11"),
            ("japaneseCounting", 12, "十二"),
            ("numberInDash", 4, "- 4 -"),
        ] {
            assert_eq!(
                format_number(format, n).as_deref(),
                Some(shown),
                "{format} {n}"
            );
        }
    }

    #[test]
    fn what_has_no_known_text_is_not_guessed() {
        assert_eq!(format_number("hebrew1", 1), None);
        assert_eq!(format_number("ganada", 0), None);
        assert_eq!(format_number("upperRoman", 4_000_000), None);
        assert_eq!(format_number("koreanCounting", 100_000), None);
        assert_eq!(format_number("upperLetter", u32::MAX), None);
    }
}
