//! What a worksheet's number format says a stored number is — shared by the spreadsheet readers.
//!
//! A workbook stores a date, a time and an amount of money as plain numbers; only the cell's
//! number format (ECMA-376 Part 1, 18.8.30 and 18.8.31) tells them from any other. A date or a
//! time is written here as what it is, in one form whatever the format's order and separators: a
//! date as `2026-03-01`, a time of day on the 24-hour clock as `16:55`, an elapsed time as
//! `26:30`. What a format that leaves out the year, the month or the day shows instead is told
//! apart ([`crate::cell_date`]). Any other number is written the way its format shows it ([`crate::cell_format`]).

use std::sync::OnceLock;

use crate::cell_date::{DateFormat, Moment};
use crate::cell_format::{numeric_sections, CellFormat};
use crate::stored_number::as_stored;

/// What a worksheet cell holds: its text, and what the text is of.
#[derive(Debug, Default)]
pub(crate) struct CellValue {
    pub(crate) text: String,
    /// The number the text shows, when it is one.
    pub(crate) number: Option<f64>,
    /// What the sheet shows, where that is not the text.
    pub(crate) displayed: Option<String>,
    pub(crate) is_error: bool,
    /// Whether it is the number zero, whatever it is written as.
    pub(crate) is_zero: bool,
}

impl From<String> for CellValue {
    fn from(text: String) -> Self {
        Self {
            text,
            ..Self::default()
        }
    }
}

impl CellValue {
    /// A text under its cell's `format`.
    pub(crate) fn text(text: String, format: &NumberFormat) -> Self {
        Self {
            // Space a format sets round the text is its place in the cell, not another text.
            displayed: format
                .code
                .displayed_text(&text)
                .filter(|shown| shown.trim() != text.trim()),
            text,
            ..Self::default()
        }
    }

    /// A number under its cell's `format`; `stored` is the number as the file has it.
    pub(crate) fn number(value: f64, stored: &str, format: &NumberFormat, date1904: bool) -> Self {
        let (written, as_number) = format.write(value, date1904);
        let text = written.unwrap_or_else(|| as_stored(stored, value));
        Self {
            number: (as_number && value.is_finite()).then_some(value),
            displayed: format.displayed(value, &text, date1904),
            text,
            is_error: false,
            is_zero: value == 0.0,
        }
    }

    /// The same in a sheet set to show no zeros, where the cell of one looks empty.
    pub(crate) fn without_zero(mut self) -> Self {
        if self.is_zero {
            self.displayed = Some(String::new());
        }
        self
    }
}

/// The number format of a cell.
#[derive(Debug, Clone)]
pub(crate) struct NumberFormat {
    /// What each section of the code for numbers shows one as.
    kinds: Vec<NumberKind>,
    /// The form each of those sections gives a date, where it is known.
    dates: Vec<DateFormat>,
    code: CellFormat,
}

impl NumberFormat {
    pub(crate) fn of_code(code: &str) -> Self {
        Self {
            kinds: numeric_sections(code).map(NumberKind::of_code).collect(),
            dates: numeric_sections(code).map(DateFormat::read).collect(),
            code: CellFormat::read(code),
        }
    }

    /// A built-in format, which a workbook need not write out.
    pub(crate) fn of_builtin(id: u32) -> &'static Self {
        static FORMATS: OnceLock<Vec<NumberFormat>> = OnceLock::new();
        let formats = FORMATS.get_or_init(|| (0..=58).map(Self::builtin).collect());
        formats.get(id as usize).unwrap_or(&formats[0])
    }

    pub(crate) fn general() -> &'static Self {
        Self::of_builtin(0)
    }

    fn builtin(id: u32) -> Self {
        // The currency formats leave the currency to the reader's language, so it is not known
        // here.
        let code = match id {
            1 => "0",
            2 => "0.00",
            3 => "#,##0",
            4 => "#,##0.00",
            5 | 6 | 37 | 38 => "#,##0;(#,##0)",
            7 | 8 | 39 | 40 => "#,##0.00;(#,##0.00)",
            9 => "0%",
            10 => "0.00%",
            11 => "0.00E+00",
            48 => "##0.0E+0",
            41 | 42 => "#,##0;(#,##0);\"-\"",
            43 | 44 => "#,##0.00;(#,##0.00);\"-\"",
            // The others for dates have a year, a month and a day, or follow the language.
            16 => "d-mmm",
            17 => "mmm-yy",
            _ => "",
        };
        Self {
            kinds: vec![NumberKind::of_builtin(id)],
            dates: match id {
                16 | 17 => vec![DateFormat::read(code)],
                _ => Vec::new(),
            },
            code: CellFormat::read(code),
        }
    }

    /// What `value` is shown as: by the section for it, and where that is one of a date's or a
    /// time's it need not be the first.
    fn kind(&self, value: f64) -> NumberKind {
        let kind = self.of_section(&self.kinds, value);
        kind.copied().unwrap_or(NumberKind::Number)
    }

    /// Of what each section has, that of the one for `value`.
    fn of_section<'a, T>(&self, each: &'a [T], value: f64) -> Option<&'a T> {
        let section = self.code.section_for(value).unwrap_or(0);
        each.get(section).or(each.first())
    }

    /// The day `value` is, and the form its section gives one.
    fn as_date(&self, value: f64, date1904: bool) -> Option<(&DateFormat, Moment)> {
        let format = self.of_section(&self.dates, value)?;
        Some((format, moment(serial(value, date1904))?))
    }

    /// What the sheet shows for `value` when that is not `text`, the way it is written here: the
    /// format rounds it, writes it with an exponent, leaves out a part of a date, or shows
    /// nothing. Any other date and a time have one form of their own here, and none of the sheet's.
    pub(crate) fn displayed(&self, value: f64, text: &str, date1904: bool) -> Option<String> {
        let shown = match self.kind(value) {
            NumberKind::Number => self.code.displayed(value),
            NumberKind::Date => {
                let (format, moment) = self.as_date(value, date1904)?;
                // The sheet has a 29 February 1900, and shows no year of five digits.
                let day = serial(value, date1904) as u32;
                let is_shown = day != NO_SUCH_DAY && moment.year <= 9999;
                is_shown.then(|| format.displayed(&moment))?
            }
            _ => None,
        };
        shown.filter(|shown| shown != text)
    }

    /// `value` as this format has it written, `None` where it is written as stored, and whether
    /// what is written is a number, not a date or a time. `date1904` is the date system that
    /// counts days from 1904 instead of 1900.
    pub(crate) fn write(&self, value: f64, date1904: bool) -> (Option<String>, bool) {
        match self.kind(value) {
            NumberKind::Number => (self.code.write(value), true),
            NumberKind::Date => {
                let period = self
                    .as_date(value, date1904)
                    .and_then(|(format, moment)| format.as_period(&moment));
                let written = period.or_else(|| NumberKind::Date.write(value, date1904));
                let as_number = written.is_none();
                (written, as_number)
            }
            kind => {
                let written = kind.write(value, date1904);
                let as_number = written.is_none();
                (written, as_number)
            }
        }
    }
}

/// What a number format shows a number as.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum NumberKind {
    /// A number, or text.
    Number,
    /// A date, with or without a time.
    Date,
    /// A time of day. `decimals` is how many digits of a second's fraction it shows.
    Time { seconds: bool, decimals: u32 },
    /// An amount of time, which may be more than a day (`[h]:mm`).
    Elapsed { seconds: bool, decimals: u32 },
}

impl NumberKind {
    /// The kind of a built-in format, which a workbook need not write out. 27–36 and 50–58 are
    /// the ones of East Asian versions; which of those are dates and which times depends on the
    /// language, but a number of a day or more is a date in all of them.
    pub(crate) fn of_builtin(id: u32) -> Self {
        match id {
            14..=17 | 22 | 27..=31 | 34..=36 | 50..=58 => Self::Date,
            18 | 20 | 32 => Self::Time {
                seconds: false,
                decimals: 0,
            },
            19 | 21 | 33 | 45 => Self::Time {
                seconds: true,
                decimals: 0,
            },
            46 => Self::Elapsed {
                seconds: true,
                decimals: 0,
            },
            47 => Self::Time {
                seconds: true,
                decimals: 1,
            },
            _ => Self::Number,
        }
    }

    /// The kind of a section of a format code; of a whole code, that of its first.
    ///
    /// Only the letters that stand for a part of the number count: not those in quotes, behind a
    /// `\`, `_` or `*`, or in brackets, which hold a color, a condition or a language -- except
    /// for an elapsed `[h]`, `[mm]` or `[ss]`.
    pub(crate) fn of_code(code: &str) -> Self {
        let (mut date, mut month, mut hour, mut second) = (false, false, false, false);
        let (mut elapsed, mut digits) = (false, false);
        let mut decimals = 0;
        // Whether the last part read was seconds, and whether a point followed them.
        let (mut after_seconds, mut in_fraction) = (false, false);
        let mut chars = code.chars();
        while let Some(c) = chars.next() {
            if in_fraction && c == '0' {
                decimals += 1;
                continue;
            }
            in_fraction = after_seconds && c == '.';
            after_seconds = false;
            match c {
                ';' => break,
                '"' => while chars.next().is_some_and(|c| c != '"') {},
                '\\' | '_' | '*' => {
                    chars.next();
                }
                '[' => {
                    let inside: String = chars.by_ref().take_while(|&c| c != ']').collect();
                    let unit = inside.chars().next().map(|c| c.to_ascii_lowercase());
                    let one_letter = inside.chars().all(|c| Some(c.to_ascii_lowercase()) == unit);
                    if one_letter && matches!(unit, Some('h' | 'm' | 's')) {
                        elapsed = true;
                        second |= unit == Some('s');
                        after_seconds = unit == Some('s');
                    }
                }
                'y' | 'Y' | 'd' | 'D' => date = true,
                // The day of the week in East Asian versions (`aaa`, `aaaa`), not `AM/PM` or `A/P`.
                'a' | 'A' if chars.as_str().to_ascii_lowercase().starts_with("aa") => date = true,
                'm' | 'M' => month = true,
                'h' | 'H' => hour = true,
                's' | 'S' => {
                    second = true;
                    after_seconds = true;
                }
                '0' | '#' | '?' => digits = true,
                // `General` is a word, not parts.
                'G' | 'g' if chars.as_str().to_ascii_lowercase().starts_with("eneral") => {
                    chars.nth("eneral".len() - 1);
                }
                _ => {}
            }
        }
        if elapsed {
            Self::Elapsed {
                seconds: second,
                decimals,
            }
        } else if date {
            Self::Date
        } else if hour || second {
            Self::Time {
                seconds: second,
                decimals,
            }
        } else if month && !digits {
            // A month by itself: with no hours or seconds beside it, `m` is not minutes.
            Self::Date
        } else {
            Self::Number
        }
    }

    /// `value` as this kind writes it; `None` for a plain number, and for one the kind has no
    /// form for (a negative date), which are written as stored. `date1904` is the date system
    /// that counts days from 1904 instead of 1900.
    pub(crate) fn write(self, value: f64, date1904: bool) -> Option<String> {
        if !value.is_finite() {
            return None;
        }
        match self {
            Self::Number => None,
            Self::Date => {
                let serial = serial(value, date1904);
                date(serial).or_else(|| {
                    // Under a day: a time in a cell formatted for a date as well.
                    (serial > 0.0 && serial < 1.0).then(|| time_of_day(serial, false, 0))
                })
            }
            Self::Time { seconds, decimals } => {
                (value >= 0.0).then(|| time_of_day(value, seconds, decimals))
            }
            Self::Elapsed { seconds, decimals } => {
                let sign = if value < 0.0 { "-" } else { "" };
                let ticks = ticks(value.abs(), decimals)?;
                Some(format!("{sign}{}", clock(ticks, seconds, decimals)))
            }
        }
    }
}

const SECONDS_PER_DAY: u64 = 86_400;

/// The most digits of a second's fraction that are written: a stored day has no more to give.
const MAX_DECIMALS: u32 = 3;

/// `days` in units of the last digit written: seconds, or tenths, hundredths or thousandths.
fn ticks(days: f64, decimals: u32) -> Option<u64> {
    let ticks = days * SECONDS_PER_DAY as f64 * 10f64.powi(decimals.min(MAX_DECIMALS) as i32);
    // Beyond this a day count is no amount of time, and its fraction is lost.
    (ticks < 1e15).then(|| ticks.round() as u64)
}

fn time_of_day(days: f64, seconds: bool, decimals: u32) -> String {
    let day = SECONDS_PER_DAY * 10u64.pow(decimals.min(MAX_DECIMALS));
    clock(
        ticks(days.fract(), decimals).unwrap_or_default() % day,
        seconds,
        decimals,
    )
}

/// `ticks` as hours and minutes, with seconds when they are asked for or not zero.
fn clock(ticks: u64, seconds: bool, decimals: u32) -> String {
    let decimals = decimals.min(MAX_DECIMALS);
    let unit = 10u64.pow(decimals);
    let (total, fraction) = (ticks / unit, ticks % unit);
    let (hour, minute, second) = (total / 3600, total % 3600 / 60, total % 60);
    let mut out = format!("{hour:02}:{minute:02}");
    if seconds || second > 0 || fraction > 0 {
        out.push_str(&format!(":{second:02}"));
        if decimals > 0 {
            out.push_str(&format!(".{fraction:0width$}", width = decimals as usize));
        }
    }
    out
}

/// The day number of 29 February 1900, which the date system has and the calendar has not.
const NO_SUCH_DAY: u32 = 60;

/// A day number of either date system as one of that of 1900.
fn serial(value: f64, date1904: bool) -> f64 {
    if date1904 {
        value + 1462.0
    } else {
        value
    }
}

/// The day and the time a serial day number of the 1900 date system is, to the second.
fn moment(serial: f64) -> Option<Moment> {
    if serial.is_nan() || serial < 1.0 {
        return None;
    }
    let seconds = ticks(serial, 0)?;
    let (number, time) = (seconds / SECONDS_PER_DAY, seconds % SECONDS_PER_DAY);
    let day = if number > NO_SUCH_DAY.into() {
        number - 1
    } else {
        number
    };
    let (year, month, day) = days_to_ymd(day as i64)?;
    Some(Moment {
        year,
        month,
        day,
        weekday: ((number + 6) % 7) as usize,
        seconds: time as u32,
    })
}

/// A serial day number of the 1900 date system as an ISO 8601 date, with its time if it has one.
fn date(serial: f64) -> Option<String> {
    let at = moment(serial)?;
    let date = format!("{:04}-{:02}-{:02}", at.year, at.month, at.day);
    Some(if at.seconds > 0 {
        format!("{date}T{}", clock(at.seconds.into(), true, 0))
    } else {
        date
    })
}

/// Convert days since December 31, 1899 to (year, month, day).
fn days_to_ymd(days: i64) -> Option<(i32, u32, u32)> {
    if days < 1 {
        return None;
    }

    // Start from 1900-01-01, which is serial day 1
    let mut year = 1900;
    let mut remaining_days = days;

    // Year loop
    loop {
        let days_in_year = if is_leap_year(year) { 366 } else { 365 };
        if remaining_days <= days_in_year {
            break;
        }
        remaining_days -= days_in_year;
        year += 1;
    }

    // Month loop
    let months_days = if is_leap_year(year) {
        [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    } else {
        [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    };

    let mut month = 1u32;
    for &days_in_month in &months_days {
        if remaining_days <= days_in_month as i64 {
            break;
        }
        remaining_days -= days_in_month as i64;
        month += 1;
    }

    let day = remaining_days.max(1) as u32;

    Some((year, month, day))
}

/// Check if a year is a leap year.
fn is_leap_year(year: i32) -> bool {
    (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn shown(code: &str, value: f64) -> Option<String> {
        NumberFormat::of_code(code).write(value, false).0
    }

    #[test]
    fn a_time_is_written_as_a_time() {
        for (code, value, want) in [
            ("h:mm", 0.7048611111111112, "16:55"),
            ("hh:mm;@", 0.375, "09:00"),
            ("h:mm:ss", 0.2638888888888889, "06:20:00"),
            ("[$-409]h:mm AM/PM", 0.7048611111111112, "16:55"),
            ("h:mm A/P", 0.7048611111111112, "16:55"),
            ("mm:ss", 0.0125, "00:18:00"),
            ("mm:ss.00", 0.0009658564814814815, "00:01:23.45"),
            ("h\"시\" mm\"분\"", 0.375, "09:00"),
            // The day a time is on is not part of it, and a second just short of midnight is it.
            ("h:mm", 45_000.5, "12:00"),
            ("h:mm", 0.999999999, "00:00"),
            // Seconds a format hides are still there.
            ("h:mm", 0.5001157407407407, "12:00:10"),
        ] {
            assert_eq!(shown(code, value).as_deref(), Some(want), "{code} {value}");
        }
    }

    #[test]
    fn an_elapsed_time_may_be_over_a_day() {
        assert_eq!(
            shown("[h]:mm", 1.1041666666666667).as_deref(),
            Some("26:30")
        );
        assert_eq!(shown("[hh]:mm:ss", 2.0).as_deref(), Some("48:00:00"));
        assert_eq!(shown("[mm]:ss", 0.0625).as_deref(), Some("01:30:00"));
        assert_eq!(shown("[h]:mm", -0.0625).as_deref(), Some("-01:30"));
    }

    #[test]
    fn a_date_is_written_as_a_date() {
        for (code, value, want) in [
            ("yyyy-mm-dd", 44197.0, "2021-01-01"),
            ("mmmm\\ d\\,\\ yyyy", 45658.0, "2025-01-01"),
            ("[$-409]mmmm\\ d\\,\\ yyyy;@", 1.0, "1900-01-01"),
            ("d/m/yy", 59.0, "1900-02-28"),
            ("yyyy-mm-dd", 61.0, "1900-03-01"),
            // A month is stored as its first day, which no one wrote.
            ("mmm", 44197.0, "2021-01"),
            ("mmm-yy", 39326.0, "2007-09"),
            ("yyyy\"년\" m\"월\"", 39326.0, "2007-09"),
            ("yyyy", 44197.0, "2021"),
            // Any other day is one.
            ("mmm-yy", 39332.0, "2007-09-07"),
            ("yyyy", 39326.0, "2007-09-01"),
            ("mmm-yy", 39326.5, "2007-09-01T12:00:00"),
            ("d-mmm", 39326.0, "2007-09-01"),
            ("aaa", 46385.0, "2026-12-29"),
            ("[$-412]aaaa;@", 46385.0, "2026-12-29"),
            ("yyyy-mm-dd(aaa)", 46385.0, "2026-12-29"),
            ("yyyy-mm-dd hh:mm", 44197.5, "2021-01-01T12:00:00"),
            // A second short of midnight by rounding is the next day, not 24 o'clock.
            ("yyyy-mm-dd hh:mm", 44197.999999999, "2021-01-02"),
            ("m/d/yy h:mm", 0.5, "12:00"),
        ] {
            assert_eq!(shown(code, value).as_deref(), Some(want), "{code} {value}");
        }
        assert_eq!(shown("yyyy-mm-dd", -1.0), None);
        assert_eq!(
            NumberKind::Date.write(0.0, true).as_deref(),
            Some("1904-01-01")
        );
    }

    #[test]
    fn a_number_is_not_taken_for_a_date() {
        for (code, want) in [
            ("0.00", "45000.50"),
            ("\"$\"#,##0.00", "$45,000.50"),
            ("0 \"days\"", "45000.5 days"),
            ("0\\d", "45000.5d"),
            ("0 \"aaa\"", "45000.5 aaa"),
            ("#,##0_d", "45,000.5"),
            ("[Red]0.0", "45000.5"),
            ("[>100]0;0", "45000.5"),
        ] {
            assert_eq!(shown(code, 45_000.5).as_deref(), Some(want), "{code}");
        }
        for code in ["General", "0.00E+00", "@", ""] {
            assert_eq!(shown(code, 45_000.5), None, "{code}");
        }
        let as_number = |code, value| NumberFormat::of_code(code).write(value, false).1;
        assert!(as_number("0%", 0.5));
        assert!(!as_number("h:mm", 0.5));
        // A date before the first one is written as the number it is stored as.
        assert!(as_number("yyyy-mm-dd", -1.0));
    }

    #[test]
    fn built_in_formats_are_known_by_number() {
        let shown = |id, value| NumberFormat::of_builtin(id).write(value, false).0;
        assert_eq!(shown(14, 44197.0).as_deref(), Some("2021-01-01"));
        assert_eq!(shown(20, 0.375).as_deref(), Some("09:00"));
        assert_eq!(shown(31, 44197.0).as_deref(), Some("2021-01-01"));
        assert_eq!(shown(46, 1.5).as_deref(), Some("36:00:00"));
        assert_eq!(shown(10, 0.5).as_deref(), Some("50.00%"));
        assert_eq!(shown(3, 3500.0).as_deref(), Some("3,500"));
        assert_eq!(shown(37, -3.0).as_deref(), Some("(3)"));
        assert_eq!(shown(41, 0.0).as_deref(), Some("-"));
        assert_eq!(shown(0, 0.5), None);
        assert_eq!(shown(2, 0.5).as_deref(), Some("0.50"));
    }

    /// A format can show some numbers as a time and others otherwise.
    #[test]
    fn the_section_for_a_number_says_what_it_is() {
        let shown = |code, value| NumberFormat::of_code(code).write(value, false).0;
        let code = "[=0]?;[<4.16666666666667][hh]:mm:ss;[hh]:mm";
        assert_eq!(shown(code, 0.5).as_deref(), Some("12:00:00"));
        assert_eq!(shown(code, 5.0).as_deref(), Some("120:00"));
        assert_eq!(
            shown("[=0]\"-\";yyyy/m/d", 46082.0).as_deref(),
            Some("2026-03-01")
        );
        assert_eq!(shown("yyyy/m/d;@", 46082.0).as_deref(), Some("2026-03-01"));
        assert_eq!(shown("yyyy/m/d;;", 46082.0).as_deref(), Some("2026-03-01"));
        assert_eq!(shown("0.0;-0.0;\"none\"", 0.0).as_deref(), Some("none"));
    }

    #[test]
    fn a_builtin_exponent_is_what_the_sheet_shows() {
        let shown = |id, value| NumberFormat::of_builtin(id).displayed(value, "", false);
        assert_eq!(shown(11, 103434343.0).as_deref(), Some("1.03E+08"));
        assert_eq!(shown(48, 12345.0).as_deref(), Some("12.3E+3"));
    }

    #[test]
    fn a_date_without_one_of_its_parts_has_what_the_sheet_shows() {
        let shown = |code: &str, value| {
            let format = NumberFormat::of_code(code);
            let text = format.write(value, false).0.unwrap_or_default();
            format.displayed(value, &text, false)
        };
        for (code, value, want) in [
            ("d-mmm", 45421.0, "9-May"),
            ("dd\\-mmm;@", 45421.0, "09-May"),
            ("mmm-yy", 39326.0, "Sep-07"),
            ("[$-409]mmm\\-yy;@", 39332.0, "Sep-07"),
            ("[$-809]mmmm\\ yyyy", 39326.0, "September 2007"),
            ("[$-en-US]mmmmm", 39326.0, "S"),
            ("m/d", 39332.0, "9/7"),
            ("m/d h:mm", 39332.5625, "9/7 13:30"),
            ("m/d h:mm AM/PM", 39332.5625, "9/7 1:30 PM"),
            ("m/d hh:mm A/P", 39332.0, "9/7 12:00 A"),
            ("[$-412]m\"월\" d\"일\"", 39332.0, "9월 7일"),
            ("dddd", 46385.0, "Tuesday"),
            ("ddd d", 46385.0, "Tue 29"),
            ("yyyy", 39326.0, "2007"),
            ("yy", 39326.0, "07"),
            ("[<1]h:mm;d-mmm", 45421.0, "9-May"),
            // The sheet's own first day is a Sunday.
            ("ddd", 1.0, "Sun"),
        ] {
            assert_eq!(shown(code, value).as_deref(), Some(want), "{code} {value}");
        }
        for (code, value) in [
            // All there, in a form of its own here.
            ("d-mmm-yy", 45421.0),
            ("yyyy-mm-dd h:mm", 45421.5),
            // The text is what is shown.
            ("yyyy-mm", 39326.0),
            // Names in another language, its calendar or digits, and the reader's own form.
            ("[$-407]d-mmm", 45421.0),
            ("[$-412]aaaa", 45421.0),
            ("[$-F800]dddd, mmmm dd", 45421.0),
            ("[DBNum1]m\"月\"", 45421.0),
            ("[$-1070000]d/m", 45421.0),
            ("ge", 45421.0),
            // No date, or one the calendar has not.
            ("d-mmm", 0.5),
            ("d-mmm", -3.0),
            ("d-mmm", 60.0),
            ("d-mmm", 3_000_000.0),
        ] {
            assert_eq!(shown(code, value), None, "{code} {value}");
        }
        let builtin = |id, value, date1904| {
            let format = NumberFormat::of_builtin(id);
            format.displayed(value, "", date1904)
        };
        assert_eq!(builtin(16, 45421.0, false).as_deref(), Some("9-May"));
        assert_eq!(builtin(17, 39326.0, false).as_deref(), Some("Sep-07"));
        assert_eq!(builtin(17, 37864.0, true).as_deref(), Some("Sep-07"));
        for id in [14, 15, 22, 28, 57] {
            assert_eq!(builtin(id, 45421.0, false), None, "{id}");
        }
    }
}
