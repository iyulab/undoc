//! A number written the way its worksheet's number format shows it (ECMA-376 Part 1, 18.8.31).
//!
//! What a format adds to a number is kept: the thousands separator, padding zeros, the text
//! around it, the sign a section gives a negative number. What a format takes away is not: digits
//! it would round off stay, so `#,##0` shows 1234.56 as `1,234.56`. What the sheet shows of the
//! number, rounded as it is there, is asked for apart ([`CellFormat::displayed`]).

/// A format code, read.
#[derive(Debug, Clone, Default)]
pub(crate) struct CellFormat {
    sections: Vec<Section>,
}

impl CellFormat {
    pub(crate) fn read(code: &str) -> Self {
        let sections = split_sections(code).into_iter().map(Section::read);
        Self {
            sections: sections.collect(),
        }
    }

    /// `value` as the format shows it; `None` where it is written as stored: `General`, an
    /// exponent or a fraction, a section that shows nothing, a number past the 15 digits a
    /// worksheet has.
    pub(crate) fn write(&self, value: f64) -> Option<String> {
        if value.abs() >= 1e15 {
            return None;
        }
        write(&self.sections, value, Digits::Kept)
    }

    /// Which of the sections for numbers shows `value`.
    pub(crate) fn section_for(&self, value: f64) -> Option<usize> {
        choose(numeric(&self.sections), value)
    }

    /// `value` as the sheet shows it, rounded to the places the format has; the sign of a section
    /// that tells negative numbers by color alone is written. `None` where the format does not
    /// say, as `General`, whose digits follow the width of the column, or is a fraction, which is
    /// not written here.
    pub(crate) fn displayed(&self, value: f64) -> Option<String> {
        write(&self.sections, value, Digits::Rounded)
    }

    /// `text` as the sheet shows it: by the fourth section, or a last one before it that has an
    /// `@`, with the text in the place of each. `None` where no section is for text, which is then
    /// shown as it is.
    pub(crate) fn displayed_text(&self, text: &str) -> Option<String> {
        let section = match self.sections.get(3) {
            Some(fourth) => fourth,
            None => self.sections.last().filter(|s| s.text)?,
        };
        if section.unknown || section.parts.contains(&Part::General) {
            return None;
        }
        let shown = section.parts.iter().filter_map(|part| match part {
            Part::Literal(literal) => Some(literal.as_str()),
            Part::Text => Some(text),
            _ => None,
        });
        Some(shown.collect())
    }
}

/// What becomes of the digits a format has no place for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Digits {
    Kept,
    Rounded,
}

/// The sections of `code` that are for numbers: up to the one for text.
pub(crate) fn numeric_sections(code: &str) -> impl Iterator<Item = &str> {
    let numeric = |code: &&str| !Section::read(code).text;
    split_sections(code).into_iter().take_while(numeric).take(3)
}

fn write(sections: &[Section], value: f64, digits: Digits) -> Option<String> {
    if !value.is_finite() {
        return None;
    }
    let rounded = digits == Digits::Rounded;
    let sections = numeric(sections);
    let index = choose(sections, value)?;
    let section = &sections[index];
    if section.unknown || (section.exponent.is_some() && !rounded) {
        return None;
    }

    // Text with no number in it can stand for the number only where it stands for that one alone.
    let says_one_value = match section.condition {
        Some((Comparison::Equal, _)) => true,
        Some(_) => false,
        None => index == 2 && sections.iter().all(|s| s.condition.is_none()),
    };
    let literals = section.literals();
    let has_number = section
        .parts
        .iter()
        .any(|p| matches!(p, Part::Digit(_) | Part::General));
    if !has_number {
        if !rounded {
            return (says_one_value && !literals.is_empty()).then_some(literals);
        }
        // A format with nothing in it at all is no format.
        return (sections.len() > 1 || !section.parts.is_empty()).then_some(literals);
    }
    if matches!(section.parts[..], [Part::General]) && index == 0 {
        return None;
    }

    let body = match section.exponent {
        Some(at) => section.fill_exponent(value.abs(), at)?,
        None => {
            let may_be_blank = rounded || (says_one_value && !literals.is_empty());
            fill(&section.parts, value.abs(), 0, may_be_blank, digits)?
        }
    };
    // The first section leaves the sign to be written. A later one says it itself, unless it is
    // the first over again, with a color to tell them apart that text does not have.
    let signed = value < 0.0
        && (index == 0
            || ((section.condition.is_some() || literals == sections[0].literals())
                && !literals.contains(['-', '('])));
    let shown = body.trim();
    Some(if signed {
        format!("-{shown}")
    } else {
        shown.to_string()
    })
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum Comparison {
    Less,
    LessOrEqual,
    Greater,
    GreaterOrEqual,
    Equal,
    NotEqual,
}

#[derive(Debug, Clone, PartialEq)]
enum Part {
    Literal(String),
    /// `0`, `#` or `?`: the place of one digit.
    Digit(char),
    Point,
    Comma,
    Percent,
    /// The number as it is.
    General,
    /// `@`: the text as it is.
    Text,
    /// `E+` or `E-`: the exponent follows, a plus written before it or not.
    Exponent(char),
}

#[derive(Debug, Clone, Default)]
struct Section {
    parts: Vec<Part>,
    condition: Option<(Comparison, f64)>,
    /// The section is for text (`@`).
    text: bool,
    /// Which of its parts begins an exponent.
    exponent: Option<usize>,
    /// It asks for something that is not written here.
    unknown: bool,
}

/// The sections of a format code: at the semicolons that are not in quotes, brackets or escaped.
fn split_sections(code: &str) -> Vec<&str> {
    let (mut sections, mut start) = (Vec::new(), 0);
    let mut chars = code.char_indices();
    while let Some((at, c)) = chars.next() {
        match c {
            '"' => while chars.next().is_some_and(|(_, c)| c != '"') {},
            '[' => while chars.next().is_some_and(|(_, c)| c != ']') {},
            '\\' | '_' | '*' => {
                chars.next();
            }
            ';' => {
                sections.push(&code[start..at]);
                start = at + 1;
            }
            _ => {}
        }
    }
    sections.push(&code[start..]);
    sections
}

fn numeric(sections: &[Section]) -> &[Section] {
    let numeric = sections.iter().take_while(|s| !s.text).count().min(3);
    &sections[..numeric]
}

/// Which section shows `value`.
fn choose(sections: &[Section], value: f64) -> Option<usize> {
    let holds = |index: usize| {
        let (comparison, bound) = sections.get(index)?.condition?;
        Some(match comparison {
            Comparison::Less => value < bound,
            Comparison::LessOrEqual => value <= bound,
            Comparison::Greater => value > bound,
            Comparison::GreaterOrEqual => value >= bound,
            Comparison::Equal => value == bound,
            Comparison::NotEqual => value != bound,
        })
    };
    let index = match (holds(0), holds(1)) {
        (Some(true), _) => 0,
        (_, Some(true)) => 1,
        (Some(_), Some(_)) => 2,
        (Some(_), None) | (None, Some(_)) => usize::from(holds(0).is_some()),
        (None, None) => match sections.len() {
            0 | 1 => 0,
            2 => usize::from(value < 0.0),
            _ if value > 0.0 => 0,
            _ if value < 0.0 => 1,
            _ => 2,
        },
    };
    (index < sections.len()).then_some(index)
}

impl Section {
    fn read(code: &str) -> Self {
        let mut section = Self::default();
        let mut chars = code.chars();
        let mut slash = false;
        while let Some(c) = chars.next() {
            match c {
                '"' => {
                    let text = chars.by_ref().take_while(|&c| c != '"').collect();
                    section.parts.push(Part::Literal(text));
                }
                '\\' => section
                    .parts
                    .extend(chars.next().map(|c| Part::Literal(c.into()))),
                // The width of a character, and a character repeated to the cell's edge.
                '_' | '*' => {
                    chars.next();
                }
                '[' => {
                    let inside: String = chars.by_ref().take_while(|&c| c != ']').collect();
                    section.bracket(&inside);
                }
                '0' | '#' | '?' => {
                    section.unknown |= slash;
                    section.parts.push(Part::Digit(c));
                }
                '1'..='9' if slash => section.unknown = true,
                '.' => section.parts.push(Part::Point),
                ',' => section.parts.push(Part::Comma),
                '%' => section.parts.push(Part::Percent),
                '@' => {
                    section.text = true;
                    section.parts.push(Part::Text);
                }
                // A fraction, whose bottom is digits or places for them.
                '/' if section.parts.iter().any(|p| matches!(p, Part::Digit(_))) => slash = true,
                'G' | 'g' if chars.as_str().to_ascii_lowercase().starts_with("eneral") => {
                    chars.nth("eneral".len() - 1);
                    section.parts.push(Part::General);
                }
                'E' | 'e'
                    if section.exponent.is_none() && chars.as_str().starts_with(['+', '-']) =>
                {
                    section.exponent = Some(section.parts.len());
                    section.parts.extend(chars.next().map(Part::Exponent));
                }
                c if c.is_ascii_alphabetic() => section.unknown = true,
                c => section.parts.push(Part::Literal(c.into())),
            }
        }
        section
    }

    /// `[...]`: a currency (`[$€-407]`), a condition (`[>=100]`), or a color or a way of writing
    /// digits, which are left out.
    fn bracket(&mut self, inside: &str) {
        if let Some(currency) = inside.strip_prefix('$') {
            let symbol = currency.split('-').next().unwrap_or_default();
            self.parts.push(Part::Literal(symbol.to_string()));
            return;
        }
        for (sign, comparison) in [
            ("<=", Comparison::LessOrEqual),
            (">=", Comparison::GreaterOrEqual),
            ("<>", Comparison::NotEqual),
            ("<", Comparison::Less),
            (">", Comparison::Greater),
            ("=", Comparison::Equal),
        ] {
            if let Some(bound) = inside.strip_prefix(sign) {
                match bound.trim().parse() {
                    Ok(bound) => self.condition = Some((comparison, bound)),
                    Err(_) => self.unknown = true,
                }
                return;
            }
        }
    }

    /// The section's own text, without the number.
    fn literals(&self) -> String {
        let text: String = self
            .parts
            .iter()
            .filter_map(|p| match p {
                Part::Literal(text) => Some(text.as_str()),
                _ => None,
            })
            .collect();
        text.trim().to_string()
    }

    /// The section with `value`, which is not negative, as a number and an exponent, the latter
    /// from its part `at` on. The exponent is a multiple of the number of places before the point.
    fn fill_exponent(&self, value: f64, at: usize) -> Option<String> {
        let is_digit = |p: &&Part| matches!(p, Part::Digit(_));
        let (number, exponent) = self.parts.split_at(at);
        let step = number
            .iter()
            .take_while(|p| **p != Part::Point)
            .filter(is_digit)
            .count()
            .max(1) as i32;
        let wanted = number.iter().filter(is_digit).count() as i32 - step;
        let mut power = 0;
        if value > 0.0 {
            let magnitude = |value: f64| format!("{value:.14e}").split_once('e')?.1.parse().ok();
            let first: i32 = magnitude(value)?;
            power = first.div_euclid(step) * step;
            // Rounding can carry into a place more.
            let (whole, _) = round(decimal(value, -power)?, wanted.max(0) as usize);
            if whole.len() as i32 > step {
                power += step;
            }
        }
        let mut out = fill(number, value, -power, true, Digits::Rounded)?;
        out.push('E');
        if power < 0 {
            out.push('-');
        } else if exponent[0] == Part::Exponent('+') {
            out.push('+');
        }
        out += &fill(&exponent[1..], power.abs().into(), 0, true, Digits::Rounded)?;
        Some(out)
    }
}

/// `parts` with the digits of `value` times ten to the `shift`, which is not negative, in their
/// places. `may_be_blank`: a zero none of the places asks for is left out.
fn fill(
    parts: &[Part],
    value: f64,
    mut shift: i32,
    may_be_blank: bool,
    digits: Digits,
) -> Option<String> {
    let rounded = digits == Digits::Rounded;
    let point = parts
        .iter()
        .position(|p| *p == Part::Point)
        .unwrap_or(parts.len());
    let is_digit = |p: &Part| matches!(p, Part::Digit(_));
    let last_whole = parts[..point].iter().rposition(is_digit);
    let last = parts.iter().rposition(is_digit);
    let last_fraction = last.filter(|&at| at > point);

    // A comma between places groups the thousands; one after the last of them, on either
    // side of the point, divides by a thousand.
    let mut grouped = false;
    for (at, part) in parts.iter().enumerate() {
        let end = if at < point {
            last_whole
        } else {
            last_fraction
        };
        match part {
            Part::Percent => shift += 2,
            Part::Comma if end.is_some_and(|end| end < at) => shift -= 3,
            Part::Comma if at < point && parts[..at].iter().any(is_digit) => {
                grouped = true;
            }
            _ => {}
        }
    }

    let zero = |parts: &[Part]| parts.contains(&Part::Digit('0'));
    let wanted = parts[point..].iter().filter(|p| is_digit(p)).count();
    let places = parts[..point].iter().filter(|p| is_digit(p)).count();
    let (whole, fraction) = match decimal(value, shift) {
        Some(number) if rounded && !parts.contains(&Part::General) => round(number, wanted),
        // A number too small to write out shows no digit.
        None if rounded => Default::default(),
        number => number?,
    };
    let has_fraction = !fraction.is_empty() || zero(&parts[point..]);
    let needs_zero = whole.is_empty() && !has_fraction && !zero(&parts[..point]) && !may_be_blank;

    let mut out = String::new();
    let put = |out: &mut String, digit: char, position: usize| {
        out.push(digit);
        if grouped && position > 0 && position % 3 == 0 {
            out.push(',');
        }
    };
    let (mut place, mut taken) = (0, 0);
    for (at, part) in parts.iter().enumerate() {
        match part {
            Part::Literal(text) => out.push_str(text),
            Part::Percent => out.push('%'),
            Part::Comma | Part::Exponent(_) | Part::Text => {}
            Part::General => {
                out.push_str(if whole.is_empty() { "0" } else { &whole });
                if !fraction.is_empty() {
                    out.push('.');
                    out.push_str(&fraction);
                }
            }
            Part::Digit(kind) if at < point => {
                let position = places - 1 - place;
                // The first place takes the digits that have none.
                if place == 0 {
                    for (i, digit) in whole.chars().enumerate() {
                        let position = whole.len() - 1 - i;
                        if position >= places {
                            put(&mut out, digit, position);
                        }
                    }
                }
                if let Some(i) = whole.len().checked_sub(position + 1) {
                    put(&mut out, char::from(whole.as_bytes()[i]), position);
                } else if *kind == '0' || (needs_zero && position == 0) {
                    put(&mut out, '0', position);
                }
                place += 1;
                if Some(at) == last_whole && wanted == 0 && !fraction.is_empty() {
                    out.push('.');
                    out.push_str(&fraction);
                }
            }
            Part::Digit(kind) => {
                match fraction[taken.min(fraction.len())..].chars().next() {
                    Some(digit) => out.push(digit),
                    None if *kind == '0' => out.push('0'),
                    None => {}
                }
                taken += 1;
                if Some(at) == last_fraction && fraction.len() > taken {
                    out.push_str(&fraction[taken..]);
                }
            }
            Part::Point if at > point => out.push('.'),
            Part::Point => {
                if places == 0 {
                    out.push_str(&whole);
                }
                if needs_zero && places == 0 {
                    out.push('0');
                }
                if wanted > 0 && (has_fraction || rounded) {
                    out.push('.');
                }
            }
        }
    }
    Some(out)
}

/// The digits before and after the point rounded to `places` after it, a half away from zero.
fn round((whole, fraction): (String, String), places: usize) -> (String, String) {
    let up = fraction.as_bytes().get(places).is_some_and(|&d| d >= b'5');
    let kept = &fraction[..places.min(fraction.len())];
    if !up {
        return (whole, kept.trim_end_matches('0').to_string());
    }
    let mut digits: Vec<u8> = whole.bytes().chain(kept.bytes()).collect();
    let mut carry = true;
    for digit in digits.iter_mut().rev() {
        carry = *digit == b'9';
        *digit = if carry { b'0' } else { *digit + 1 };
        if !carry {
            break;
        }
    }
    let mut digits: String = digits.into_iter().map(char::from).collect();
    let mut point = whole.len();
    if carry {
        digits.insert(0, '1');
        point += 1;
    }
    let (whole, fraction) = digits.split_at(point);
    (
        whole.to_string(),
        fraction.trim_end_matches('0').to_string(),
    )
}

/// The digits of `value` times ten to the `shift`, before and after the point, without the zeros
/// that pad them. A worksheet's numbers have 15 digits; what a binary fraction has past them is
/// not part of the number.
fn decimal(value: f64, shift: i32) -> Option<(String, String)> {
    if value == 0.0 {
        return Some(Default::default());
    }
    let written = format!("{value:.14e}");
    let (digits, exponent) = written.split_once('e')?;
    let digits = digits.replace('.', "");
    let digits = digits.trim_end_matches('0');
    let point = exponent.parse::<i32>().ok()? + 1 + shift;
    // Too small a number to write out.
    if point < -20 {
        return None;
    }
    Some(if point <= 0 {
        let zeros = "0".repeat(point.unsigned_abs() as usize);
        (String::new(), zeros + digits)
    } else {
        let point = point as usize;
        let whole = format!("{digits:0<point$}");
        let fraction = digits.get(point..).unwrap_or_default().to_string();
        (whole[..point].to_string(), fraction)
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn write(code: &str, value: f64) -> Option<String> {
        CellFormat::read(code).write(value)
    }

    #[track_caller]
    fn check(cases: &[(&str, f64, &str)]) {
        for &(code, value, want) in cases {
            assert_eq!(write(code, value).as_deref(), Some(want), "{code} {value}");
        }
    }

    #[test]
    fn a_text_is_shown_by_the_section_for_it() {
        for (code, shown) in [
            ("\"No. \"@", Some("No. A-1")),
            ("0;-0;0;\"<\"@\">\"", Some("<A-1>")),
            ("@", Some("A-1")),
            ("@@", Some("A-1A-1")),
            ("yyyy/m/d;@", Some("A-1")),
            // Four sections and nothing in the one for text, or no text in it.
            (";;;", Some("")),
            ("0;0;0;", Some("")),
            ("0;0;0;\"text\"", Some("text")),
            // No section for text.
            ("General", None),
            ("0.00", None),
            (";;", None),
            ("0;0;0;General", None),
        ] {
            let format = CellFormat::read(code);
            assert_eq!(format.displayed_text("A-1").as_deref(), shown, "{code}");
        }
    }

    #[test]
    fn what_a_format_adds_is_written() {
        check(&[
            ("#,##0", 3500.0, "3,500"),
            ("#,##0", 999.0, "999"),
            ("#,##0", 1234567890.0, "1,234,567,890"),
            ("#,##0", 0.0, "0"),
            ("#,##0.00", 1234.5, "1,234.50"),
            ("0.00", 1.5, "1.50"),
            ("0.00", 0.0, "0.00"),
            ("000", 7.0, "007"),
            ("000", 1234.0, "1234"),
            ("0,000", 7.0, "0,007"),
            ("#,##0\" 회\"", 12345.0, "12,345 회"),
            ("\"₩\"#,##0", 3500.0, "₩3,500"),
            ("[$₩-412]#,##0", 3500.0, "₩3,500"),
            ("[$-409]0.0", 2.0, "2.0"),
            ("0\\d", 3.0, "3d"),
            ("General\"개\"", 1.25, "1.25개"),
            ("0.0%", 0.4, "40.0%"),
            ("0%", 0.07, "7%"),
            ("0%", -1.5, "-150%"),
            ("\"₩\"#,##0", -3.0, "-₩3"),
            ("#", 0.0, "0"),
            ("#,###", 0.0, "0"),
            ("#.##", 3.0, "3"),
        ]);
    }

    #[test]
    fn text_between_the_digits_stays_between_them() {
        check(&[
            ("000\\-00\\-00000", 1234567890.0, "123-45-67890"),
            ("000-0000-0000", 1012345678.0, "010-1234-5678"),
            ("[<=9999999]###-####;(###) ###-####", 5551234.0, "555-1234"),
            (
                "[<=9999999]###-####;(###) ###-####",
                2065551234.0,
                "(206) 555-1234",
            ),
        ]);
    }

    #[test]
    fn digits_a_format_would_drop_are_kept() {
        check(&[
            ("#,##0", 1234.56, "1,234.56"),
            ("0\" kg\"", 2.5, "2.5 kg"),
            ("0.0", 0.125, "0.125"),
            ("0%", 0.2534, "25.34%"),
            ("0%", 0.00005, "0.005%"),
            // In thousands: the comma at the end moves the point.
            ("#,##0,\"천\"", 1234567.0, "1,234.567천"),
            ("#,##0,,", 5000000.0, "5"),
            // The end of a binary fraction is not a digit of the number.
            ("0.00", 1234.5600000000001, "1234.56"),
            ("0%", 0.1 + 0.2, "30%"),
        ]);
    }

    #[test]
    fn a_section_says_the_sign() {
        let accounting = "_-\"₩\"* #,##0_-;\\-\"₩\"* #,##0_-;_-\"₩\"* \"-\"_-;_-@_-";
        let two_places = "_-* #,##0.00_-;\\-* #,##0.00_-;_-* \"-\"??_-;_-@_-";
        check(&[
            ("#,##0;(#,##0)", -3.0, "(3)"),
            ("#,##0;△#,##0", -1500.0, "△1,500"),
            // Told apart by color alone: the sign is written.
            ("#,##0;[Red]#,##0", -3.0, "-3"),
            ("#,##0;[Red]\\-#,##0", -3.0, "-3"),
            (accounting, 3500.0, "₩3,500"),
            (accounting, -3500.0, "-₩3,500"),
            (accounting, 0.0, "₩-"),
            (two_places, 0.0, "-"),
            (two_places, 1.5, "1.50"),
            ("[=1]\"남\";[=2]\"여\";0", 1.0, "남"),
            ("[=1]\"남\";[=2]\"여\";0", 2.0, "여"),
            ("[=1]\"남\";[=2]\"여\";0", 3.0, "3"),
            ("[>=100]0.0;0.00", 5.0, "5.00"),
        ]);
    }

    #[test]
    fn a_number_a_format_does_not_show_is_left_as_stored() {
        for (code, value) in [
            ("General", 1.5),
            ("", 1.5),
            ("@", 1.5),
            ("0.00E+00", 12345.0),
            ("# ?/?", 0.5),
            ("0\" in\" 0/16", 1.5),
            (";;;", 5.0),
            ("0;-0;;@", 0.0),
            // One text for many numbers does not say which.
            ("\"over\"", 7.0),
            ("[>100]\"over\";0", 150.0),
            ("0", 1e15),
            ("0", f64::NAN),
            ("0.00", 1e-300),
        ] {
            assert_eq!(write(code, value), None, "{code} {value}");
        }
    }

    #[test]
    fn what_the_sheet_shows_is_rounded() {
        for (code, value, want) in [
            ("0.0%", 0.869166666666667, "86.9%"),
            ("0%", 0.875, "88%"),
            ("0.0", 66.47, "66.5"),
            ("#,##0", 15230.5, "15,231"),
            ("0.00;[Red](0.00)", -0.0254, "(0.03)"),
            ("#,##0,", 1234567.0, "1,235"),
            ("#,##0.0,,\"M\"", 1250000.0, "1.3M"),
            // A half is the decimal's, not that of the binary fraction nearest to it.
            ("0.00", 1.005, "1.01"),
            ("0.0", 0.25, "0.3"),
            ("0.0", -0.25, "-0.3"),
            ("0", 0.4999999999999999, "1"),
            ("0", 0.499999999999999, "0"),
            // Rounding carries.
            ("#,##0", 999.5, "1,000"),
            ("0.00", 9.999, "10.00"),
            ("0.0#", 1.96, "1.96"),
            ("0.0#", 1.999, "2.0"),
            // As it is where the format has a place for every digit.
            ("#,##0", 3500.0, "3,500"),
            ("000", 7.0, "007"),
            ("0.00", 1e-300, "0.00"),
            ("0", 12345678901234567.0, "12345678901234600"),
            // A color does not show in text.
            ("#,##0;[Red]#,##0", -3.4, "-3"),
            // Text for many numbers, and nothing at all.
            ("[>100]\"over\";0", 150.0, "over"),
            (";;;", 5.0, ""),
            ("#,###", 0.0, ""),
            ("0.00E+00", 12345.0, "1.23E+04"),
            ("0.00E+00", 0.00012345, "1.23E-04"),
            ("0.00E+00", 9.999, "1.00E+01"),
            ("0.00E+00", 0.0, "0.00E+00"),
            ("0.00E+00", -12345.0, "-1.23E+04"),
            ("0E-0", 1500.0, "2E3"),
            ("##0.0E+0", 12345.0, "12.3E+3"),
            ("##0.0E+0", 999960.0, "1.0E+6"),
        ] {
            let shown = CellFormat::read(code).displayed(value);
            assert_eq!(shown.as_deref(), Some(want), "{code} {value}");
        }
    }

    #[test]
    fn what_a_format_does_not_say_is_not_guessed() {
        for code in ["General", "", "@", "# ?/?", "General;-General"] {
            assert_eq!(CellFormat::read(code).displayed(0.5), None, "{code}");
        }
    }

    #[test]
    fn a_malformed_code_is_no_trouble() {
        for code in [
            "\"", "[", "\\", "_", "*", "0.0.0", ",", ".", "[>x]0", ";", "%", "#,", "?.?", "E+",
            "E+0", "0E+", "0E+0E+0", ".E-0.", "0E+0.0", "0/E+0",
        ] {
            for value in [0.0, 0.5, -12345.678, 1e300, 5e-324] {
                let _ = write(code, value);
                let _ = CellFormat::read(code).displayed(value);
            }
        }
    }
}
