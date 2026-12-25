//! A number written as its file has it.

/// `value` as the file has it, `stored`, without what a binary fraction adds past the 15 digits
/// a worksheet has: `128.61369` for `128.61368999999999`.
pub(crate) fn as_stored(stored: &str, value: f64) -> String {
    let mantissa = stored.split(['e', 'E']).next().unwrap_or_default();
    let digits = mantissa.trim_start_matches(['+', '-', '0', '.']);
    let digits = digits.bytes().filter(u8::is_ascii_digit).count();
    if digits <= 15 || value.fract() == 0.0 {
        return stored.to_string();
    }
    match format!("{value:.14e}").parse::<f64>() {
        Ok(rounded) if mantissa.len() < stored.len() => format!("{rounded:E}"),
        Ok(rounded) => rounded.to_string(),
        Err(_) => stored.to_string(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_stored_number_has_the_digits_a_worksheet_has() {
        for (stored, written) in [
            ("128.61368999999999", "128.61369"),
            ("35.731400000000001", "35.7314"),
            ("-0.30000000000000004", "-0.3"),
            ("1.2300000000000001E-5", "1.23E-5"),
            // Fifteen digits or fewer, and whole numbers, are as they are.
            ("0.000123456789012345", "0.000123456789012345"),
            ("1.50", "1.50"),
            ("1E-3", "1E-3"),
            ("12345678901234567", "12345678901234567"),
        ] {
            assert_eq!(as_stored(stored, stored.parse().unwrap()), written);
        }
    }
}
