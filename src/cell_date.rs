//! A date the way its worksheet's number format shows it (ECMA-376 Part 1, 18.8.31).
//!
//! A date is written in one form whatever its format ([`crate::cell_number`]), which says all a
//! format with a year, a month and a day shows. One that leaves a part out shows something else:
//! 39326 under `mmm-yy` is `Sep-07`, not 1 September.

/// A day of the calendar, and the time on it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Moment {
    pub(crate) year: i32,
    pub(crate) month: u32,
    pub(crate) day: u32,
    /// From Sunday, as the sheet counts it: the 1900 date system has a day the calendar has not,
    /// and its days of the week before that one are not the calendar's.
    pub(crate) weekday: usize,
    /// Since midnight.
    pub(crate) seconds: u32,
}

#[derive(Debug, Clone, PartialEq)]
enum Part {
    Literal(char),
    /// A letter that stands for a part of the date, and how many of it there are.
    Field(Field, usize),
    /// `AM/PM`, or `A/P`.
    HalfDay {
        short: bool,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Field {
    Year,
    Month,
    Day,
    Hour,
    Minute,
    Second,
}

/// A section of a format code that shows a date.
#[derive(Debug, Clone, Default)]
pub(crate) struct DateFormat {
    parts: Vec<Part>,
    has_year: bool,
    has_month: bool,
    has_day: bool,
    has_weekday: bool,
    /// It asks for something that is not written here: another calendar or way of writing digits,
    /// the names of another language, the form set in the reader's own system.
    unknown: bool,
}

impl DateFormat {
    pub(crate) fn read(section: &str) -> Self {
        let mut format = Self::default();
        let mut foreign = false;
        let mut chars = section.chars().peekable();
        while let Some(c) = chars.next() {
            let letter = c.to_ascii_lowercase();
            match letter {
                '"' => {
                    let quoted = chars.by_ref().take_while(|&c| c != '"');
                    format.parts.extend(quoted.map(Part::Literal));
                }
                '\\' => format.parts.extend(chars.next().map(Part::Literal)),
                // The width of a character, and a character repeated to the cell's edge.
                '_' => {
                    chars.next();
                    format.parts.push(Part::Literal(' '));
                }
                '*' => {
                    chars.next();
                }
                '[' => {
                    let inside: String = chars.by_ref().take_while(|&c| c != ']').collect();
                    match inside.strip_prefix("$-") {
                        Some(locale) => match Locale::read(locale) {
                            Locale::English => foreign = false,
                            Locale::Other => foreign = true,
                            Locale::Unknown => format.unknown = true,
                        },
                        // A condition or a color says nothing of the form.
                        None if inside.starts_with(['<', '>', '=']) => {}
                        None => format.unknown |= !is_color(&inside),
                    }
                }
                'a' => {
                    let rest: String = chars.clone().take(4).collect::<String>().to_lowercase();
                    let taken = if rest.starts_with("m/pm") {
                        format.parts.push(Part::HalfDay { short: false });
                        4
                    } else if rest.starts_with("/p") {
                        format.parts.push(Part::HalfDay { short: true });
                        2
                    } else {
                        // The day of the week in East Asian versions.
                        format.has_weekday |= rest.starts_with("aa");
                        format.unknown = true;
                        0
                    };
                    chars.by_ref().take(taken).for_each(drop);
                }
                'y' | 'm' | 'd' | 'h' | 's' => {
                    let mut count = 1;
                    while chars
                        .next_if(|next| next.to_ascii_lowercase() == letter)
                        .is_some()
                    {
                        count += 1;
                    }
                    let field = match letter {
                        'y' => Field::Year,
                        'm' => Field::Month,
                        'd' => Field::Day,
                        'h' => Field::Hour,
                        _ => Field::Second,
                    };
                    format.parts.push(Part::Field(field, count));
                }
                // The year of an era, or of the Buddhist calendar.
                'e' | 'b' => {
                    format.has_year = true;
                    format.unknown = true;
                }
                // Digits are a fraction of a second here.
                '0' | '#' | '?' | '@' => format.unknown = true,
                _ if c.is_ascii_alphabetic() => format.unknown = true,
                _ => format.parts.push(Part::Literal(c)),
            }
        }
        format.tell_minutes();
        for part in &format.parts {
            match part {
                Part::Field(Field::Year, _) => format.has_year = true,
                Part::Field(Field::Month, count) => {
                    format.has_month = true;
                    format.unknown |= foreign && *count > 2;
                }
                Part::Field(Field::Day, count) if *count > 2 => {
                    format.has_weekday = true;
                    format.unknown |= foreign;
                }
                Part::Field(Field::Day, _) => format.has_day = true,
                Part::HalfDay { .. } => format.unknown |= foreign,
                _ => {}
            }
        }
        format
    }

    /// An `m` or `mm` right after the hours or right before the seconds is minutes.
    fn tell_minutes(&mut self) {
        let fields: Vec<usize> = (0..self.parts.len())
            .filter(|&at| matches!(self.parts[at], Part::Field(..)))
            .collect();
        let is = |parts: &[Part], at: Option<&usize>, field| {
            at.is_some_and(|&at| matches!(parts[at], Part::Field(f, _) if f == field))
        };
        for (nth, &at) in fields.iter().enumerate() {
            let before = nth.checked_sub(1).and_then(|nth| fields.get(nth));
            let minutes = matches!(self.parts[at], Part::Field(Field::Month, 1 | 2))
                && (is(&self.parts, before, Field::Hour)
                    || is(&self.parts, fields.get(nth + 1), Field::Second));
            if let (true, Part::Field(field, _)) = (minutes, &mut self.parts[at]) {
                *field = Field::Minute;
            }
        }
    }

    /// What the sheet shows for `moment`, where the format leaves out its year, month or day.
    /// Names are the English ones, which are also those of a format that names no language.
    pub(crate) fn displayed(&self, moment: &Moment) -> Option<String> {
        if self.unknown || (self.has_year && self.has_month && self.has_day) {
            return None;
        }
        let by_halves = self.parts.iter().any(|p| matches!(p, Part::HalfDay { .. }));
        let hour = moment.seconds / 3600;
        let mut out = String::new();
        for part in &self.parts {
            let (value, width) = match *part {
                Part::Literal(c) => {
                    out.push(c);
                    continue;
                }
                Part::HalfDay { short } => {
                    let half = if hour < 12 { "AM" } else { "PM" };
                    out.push_str(if short { &half[..1] } else { half });
                    continue;
                }
                Part::Field(Field::Month, count @ 3..) => {
                    out.push_str(name(MONTHS[moment.month as usize - 1], count));
                    continue;
                }
                Part::Field(Field::Day, count @ 3..) => {
                    out.push_str(name(WEEKDAYS[moment.weekday], count.min(4)));
                    continue;
                }
                Part::Field(Field::Year, 1 | 2) => (moment.year as u32 % 100, 2),
                Part::Field(Field::Year, _) => (moment.year as u32, 4),
                Part::Field(Field::Month, width) => (moment.month, width),
                Part::Field(Field::Day, width) => (moment.day, width),
                Part::Field(Field::Hour, width) if by_halves => ((hour + 11) % 12 + 1, width),
                Part::Field(Field::Hour, width) => (hour, width),
                Part::Field(Field::Minute, width) => (moment.seconds / 60 % 60, width),
                Part::Field(Field::Second, width) => (moment.seconds % 60, width),
            };
            out.push_str(&format!("{value:0width$}", width = width.min(4)));
        }
        Some(out.trim().to_string())
    }

    /// `moment` without the parts the format leaves out, where they are those of a month or a year
    /// that is stored as its first day: the day is then nobody's. Any other date is all of it
    /// there, whatever its format shows.
    pub(crate) fn as_period(&self, moment: &Moment) -> Option<String> {
        if self.has_day || self.has_weekday || moment.day != 1 || moment.seconds != 0 {
            return None;
        }
        if self.has_month {
            Some(format!("{:04}-{:02}", moment.year, moment.month))
        } else {
            (self.has_year && moment.month == 1).then(|| format!("{:04}", moment.year))
        }
    }
}

enum Locale {
    English,
    Other,
    Unknown,
}

impl Locale {
    /// Of the `409` in `[$-409]`, or the `en-US` in `[$-en-US]`.
    fn read(locale: &str) -> Self {
        // One with more than a language sets a calendar or digits, and these two stand for the
        // date and the time as the reader's system has them.
        match u32::from_str_radix(locale, 16) {
            Ok(0xF800 | 0xF400 | 0x1_0000..) => Self::Unknown,
            // The low ten bits are the language, whatever the country.
            Ok(id) if id & 0x3FF == 0x09 => Self::English,
            Ok(_) => Self::Other,
            Err(_) if locale.contains(',') => Self::Unknown,
            Err(_) if locale.to_ascii_lowercase().starts_with("en") => Self::English,
            Err(_) => Self::Other,
        }
    }
}

fn is_color(inside: &str) -> bool {
    let inside = inside.to_ascii_lowercase();
    const COLORS: [&str; 8] = [
        "black", "blue", "cyan", "green", "magenta", "red", "white", "yellow",
    ];
    COLORS.contains(&inside.as_str()) || inside.starts_with("color")
}

/// `name` as `count` letters of a format ask for it: short, whole, or its first letter.
fn name(name: &str, count: usize) -> &str {
    match count {
        3 => &name[..3],
        5 => &name[..1],
        _ => name,
    }
}

const MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];

const WEEKDAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];
