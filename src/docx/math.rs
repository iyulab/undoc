//! Office Math (`m:oMath`, ECMA-376 Part 1 22.1) as one line of text, in the linear form of
//! Unicode Technical Note 28, which is also what Word writes an equation as when it is made
//! linear: `x^2`, `(a+b)/2`, `√(x)`, `∑_(i=1)^n`.

use quick_xml::events::BytesStart;

/// An element being read: its name, its finished children, and the characters its properties
/// name (`m:chr`, `m:begChr`, `m:sepChr`, `m:endChr`).
#[derive(Default)]
struct Frame {
    name: String,
    joins: Joins,
    children: Vec<(String, String)>,
    text: String,
    chars: Vec<(String, String)>,
}

/// How the text of an element meets the text beside it.
///
/// An operand is every letter and digit in a row (UTN 28, 2.1), so where a structure ends in one,
/// or begins with one that would take in what stands before it, a letter or digit beside it has
/// to be kept off by a space: `1/2 x` is not `1/2x`.
#[derive(Clone, Copy, Default)]
struct Joins {
    start: Start,
    /// Whether it ends in an operand of its own.
    ends_in_operand: bool,
}

#[derive(Clone, Copy, Default, PartialEq)]
enum Start {
    /// Plain characters, which go on from those before them.
    #[default]
    Plain,
    /// The base of a script: one character, so that a letter before it is no part of it, but a
    /// number is read whole.
    Base,
    /// An operand, or a script with its base after it.
    Operand,
}

impl Joins {
    /// How the structure `name` meets what is beside it; `None` for what only holds others.
    fn of(name: &str) -> Option<Self> {
        let start = match name {
            "m:f" | "m:sPre" | "m:func" | "m:limLow" | "m:limUpp" => Start::Operand,
            "m:sSup" | "m:sSub" | "m:sSubSup" => Start::Base,
            "m:rad" | "m:nary" | "m:d" | "m:acc" | "m:bar" | "m:m" | "m:eqArr" => Start::Plain,
            _ => return None,
        };
        Some(Self {
            start,
            ends_in_operand: true,
        })
    }

    /// Whether a space has to stand between `before`, which this ends, and `after`.
    fn needs_space(self, before: &str, next: Joins, after: &str) -> bool {
        let (Some(last), Some(first)) = (before.chars().next_back(), after.chars().next()) else {
            return false;
        };
        let script = next.start == Start::Operand && matches!(first, '_' | '^');
        last.is_alphanumeric()
            && (first.is_alphanumeric() || script)
            && (self.ends_in_operand
                || next.start == Start::Operand
                || (next.start == Start::Base && last.is_numeric() && first.is_numeric()))
    }
}

/// Reads one `m:oMath` element, fed the events of the document it stands in.
#[derive(Default)]
pub(super) struct MathReader {
    stack: Vec<Frame>,
    in_text: bool,
}

impl MathReader {
    /// Whether an equation is open, and its events go to this reader.
    pub fn is_open(&self) -> bool {
        !self.stack.is_empty()
    }

    pub fn start(&mut self, e: &BytesStart<'_>) {
        let name = e.name().as_ref().to_string();
        self.in_text = name == "m:t";
        self.note_char(e);
        self.stack.push(Frame {
            name,
            ..Frame::default()
        });
    }

    pub fn empty(&mut self, e: &BytesStart<'_>) {
        self.note_char(e);
    }

    /// A property naming a character belongs to the element its property list is in.
    fn note_char(&mut self, e: &BytesStart<'_>) {
        let name = e.name();
        let name = name.as_ref();
        if !matches!(
            name,
            "m:chr" | "m:begChr" | "m:sepChr" | "m:endChr" | "m:type" | "m:pos"
        ) {
            return;
        }
        let value = e
            .attributes()
            .flatten()
            .find(|a| a.key.as_ref() == "m:val")
            .map(|a| crate::decode::attr_value(&a))
            .unwrap_or_default();
        if let Some(owner) = self.stack.len().checked_sub(2) {
            self.stack[owner].chars.push((name.to_string(), value));
        }
    }

    pub fn text(&mut self, text: &str) {
        if self.in_text {
            if let Some(frame) = self.stack.last_mut() {
                frame.text.push_str(text);
            }
        }
    }

    /// Close the open element; the equation's text when that was the `m:oMath` itself.
    pub fn end(&mut self) -> Option<String> {
        self.in_text = false;
        let frame = self.stack.pop()?;
        let text = linear(&frame);
        let joins = Joins::of(&frame.name).unwrap_or(frame.joins);
        match self.stack.last_mut() {
            Some(parent) => {
                if parent.joins.needs_space(&parent.text, joins, &text) {
                    parent.text.push(' ');
                }
                if !text.is_empty() {
                    if parent.text.is_empty() {
                        parent.joins.start = joins.start;
                    }
                    parent.joins.ends_in_operand = joins.ends_in_operand;
                }
                parent.text.push_str(&text);
                parent.children.push((frame.name, text));
                None
            }
            None => Some(text.trim().to_string()),
        }
    }
}

fn linear(frame: &Frame) -> String {
    let child = |name: &str| {
        frame
            .children
            .iter()
            .find(|(n, _)| n == name)
            .map_or("", |(_, text)| text.as_str())
    };
    let every = |name: &str, between: &str| {
        frame
            .children
            .iter()
            .filter(|(n, _)| n == name)
            .map(|(_, text)| text.as_str())
            .collect::<Vec<_>>()
            .join(between)
    };
    let given = |name: &str| {
        frame
            .chars
            .iter()
            .find(|(n, _)| n == name)
            .map(|(_, value)| value.as_str())
    };
    let scripts = |sub: &str, sup: &str| {
        let mut out = String::new();
        for (mark, text) in [('_', sub), ('^', sup)] {
            if !text.is_empty() {
                out.push(mark);
                out.push_str(&operand(text));
            }
        }
        out
    };
    match frame.name.as_str() {
        "m:f" => {
            let (num, den) = (child("m:num"), child("m:den"));
            match given("m:type") {
                Some("noBar") => format!("({num}¦{den})"),
                _ => format!("{}/{}", operand(num), operand(den)),
            }
        }
        "m:sSup" | "m:sSub" | "m:sSubSup" => format!(
            "{}{}",
            operand(child("m:e")),
            scripts(child("m:sub"), child("m:sup"))
        ),
        "m:sPre" => format!(
            "{} {}",
            scripts(child("m:sub"), child("m:sup")),
            child("m:e")
        ),
        "m:limLow" => format!("{}{}", child("m:e"), scripts(child("m:lim"), "")),
        "m:limUpp" => format!("{}{}", child("m:e"), scripts("", child("m:lim"))),
        "m:rad" => match child("m:deg") {
            "" => format!("√({})", child("m:e")),
            deg => format!("√({deg}&{})", child("m:e")),
        },
        "m:nary" => format!(
            "{}{} {}",
            given("m:chr").unwrap_or("∫"),
            scripts(child("m:sub"), child("m:sup")),
            child("m:e")
        ),
        "m:d" => format!(
            "{}{}{}",
            given("m:begChr").unwrap_or("("),
            every("m:e", given("m:sepChr").unwrap_or("|")),
            given("m:endChr").unwrap_or(")")
        ),
        "m:func" => {
            let (name, argument) = (child("m:fName"), child("m:e"));
            let between = if argument.starts_with('(') { "" } else { " " };
            format!("{name}{between}{argument}")
        }
        "m:acc" => format!(
            "{}{}",
            operand(child("m:e")),
            given("m:chr").unwrap_or("\u{0302}")
        ),
        "m:bar" => match given("m:pos") {
            Some("top") => format!("¯{}", operand(child("m:e"))),
            _ => format!("▁{}", operand(child("m:e"))),
        },
        "m:mr" => every("m:e", "&"),
        "m:m" => format!("■({})", every("m:mr", "@")),
        "m:eqArr" => format!("█({})", every("m:e", "@")),
        // Everything else -- runs, groups, boxes -- is what it holds, in order.
        _ => frame.text.clone(),
    }
}

/// `text` as one operand: in parentheses unless it is one number or word, or has brackets.
fn operand(text: &str) -> String {
    let bracketed = text.starts_with('(')
        && text.ends_with(')')
        && text
            .char_indices()
            .scan(0i32, |depth, (at, c)| {
                *depth += i32::from(c == '(') - i32::from(c == ')');
                Some((at, *depth))
            })
            .all(|(at, depth)| depth > 0 || at + 1 == text.len());
    if bracketed || text.chars().count() <= 1 || text.chars().all(char::is_alphanumeric) {
        text.to_string()
    } else {
        format!("({text})")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn read(xml: &str) -> String {
        let mut reader = crate::decode::reader_for(xml);
        let mut math = MathReader::default();
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf).unwrap() {
                quick_xml::events::Event::Start(ref e) => math.start(e),
                quick_xml::events::Event::Empty(ref e) => math.empty(e),
                quick_xml::events::Event::Text(ref e) => {
                    math.text(&crate::decode::decode_text_lossy(e));
                }
                quick_xml::events::Event::End(_) => {
                    if let Some(text) = math.end() {
                        return text;
                    }
                }
                quick_xml::events::Event::Eof => panic!("unfinished equation"),
                _ => {}
            }
            buf.clear();
        }
    }

    fn r(text: &str) -> String {
        format!("<m:r><m:t>{text}</m:t></m:r>")
    }

    #[test]
    fn structures_are_written_in_linear_form() {
        for (xml, shown) in [
            (format!("{}{}", r("E="), r("m")), "E=m"),
            (
                format!("<m:sSup><m:e>{}</m:e><m:sup>{}</m:sup></m:sSup>", r("c"), r("2")),
                "c^2",
            ),
            (
                format!("<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>", r("a+b"), r("2")),
                "(a+b)/2",
            ),
            (
                format!(
                    r#"<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:nary>"#,
                    r("i=1"), r("n"), r("i")
                ),
                "∑_(i=1)^n i",
            ),
            (
                format!("<m:rad><m:deg/><m:e>{}</m:e></m:rad>", r("x")),
                "√(x)",
            ),
            (
                format!(
                    r#"<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e>{}</m:e></m:d>"#,
                    r("x")
                ),
                "[x]",
            ),
            (
                format!(
                    "<m:m><m:mr><m:e>{}</m:e><m:e>{}</m:e></m:mr><m:mr><m:e>{}</m:e><m:e>{}</m:e></m:mr></m:m>",
                    r("a"), r("b"), r("c"), r("d")
                ),
                "■(a&b@c&d)",
            ),
        ] {
            assert_eq!(read(&format!("<m:oMath>{xml}</m:oMath>")), shown);
        }
    }

    #[test]
    fn what_stands_beside_a_structure_is_no_part_of_it() {
        let half = format!(
            "<m:f><m:num>{}</m:num><m:den>{}</m:den></m:f>",
            r("1"),
            r("2")
        );
        let sup = |base: &str| {
            format!(
                "<m:sSup><m:e>{}</m:e><m:sup>{}</m:sup></m:sSup>",
                r(base),
                r("2")
            )
        };
        let sub = format!(
            "<m:sSub><m:e>{}</m:e><m:sub>{}</m:sub></m:sSub>",
            r("x"),
            r("i")
        );
        let pre = format!(
            "<m:sPre><m:sub>{}</m:sub><m:sup>{}</m:sup><m:e>{}</m:e></m:sPre>",
            r("2"),
            r("4"),
            r("H")
        );
        for (xml, shown) in [
            (format!("{half}{}", r("x")), "1/2 x"),
            (format!("{half}{}", sup("x")), "1/2 x^2"),
            (format!("{}{half}", r("x")), "x 1/2"),
            (format!("{half}{half}"), "1/2 1/2"),
            (format!("{sub}{}", r("2")), "x_i 2"),
            (format!("{}{pre}", r("a")), "a _2^4 H"),
            // A group or a box is no structure of its own.
            (
                format!("<m:box><m:e>{half}</m:e></m:box>{}", r("x")),
                "1/2 x",
            ),
            (
                format!("{}<m:box><m:e>{half}</m:e></m:box>", r("x")),
                "x 1/2",
            ),
            // What ends the operand by itself needs no space.
            (format!("{half}{}", r("+x")), "1/2+x"),
            (format!("{half}{}", r(" x")), "1/2 x"),
            (format!("{}{}", r("E=m"), sup("c")), "E=mc^2"),
            (format!("{}{}", r("2"), sup("x")), "2x^2"),
            (format!("{}{}", r("2"), sup("10")), "2 10^2"),
            (format!("{}{}", r("2"), r("x")), "2x"),
        ] {
            assert_eq!(read(&format!("<m:oMath>{xml}</m:oMath>")), shown);
        }
    }

    #[test]
    fn an_operand_with_two_bracketed_parts_is_still_bracketed() {
        assert_eq!(operand("(a)(b)"), "((a)(b))");
        assert_eq!(operand("(a+b)"), "(a+b)");
    }
}
