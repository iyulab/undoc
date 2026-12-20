//! Office Math (`m:oMath`, ECMA-376 Part 1 22.1) as one line of text, in the linear form of
//! Unicode Technical Note 28, which is also what Word writes an equation as when it is made
//! linear: `x^2`, `(a+b)/2`, `√(x)`, `∑_(i=1)^n`.

use quick_xml::events::BytesStart;

/// An element being read: its name, its finished children, and the characters its properties
/// name (`m:chr`, `m:begChr`, `m:sepChr`, `m:endChr`).
#[derive(Default)]
struct Frame {
    name: String,
    children: Vec<(String, String)>,
    text: String,
    chars: Vec<(String, String)>,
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
        match self.stack.last_mut() {
            Some(parent) => {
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
    fn an_operand_with_two_bracketed_parts_is_still_bracketed() {
        assert_eq!(operand("(a)(b)"), "((a)(b))");
        assert_eq!(operand("(a+b)"), "(a+b)");
    }
}
