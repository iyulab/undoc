//! XLSX shared strings parsing.

use super::xstring::decode_xstring;
use crate::decode::{decode_text_lossy, resolve_general_ref};
use crate::error::Result;

/// The most characters Excel lets a cell hold (Excel specifications and limits: 32,767). A shared
/// string is read once and then shown by every cell that points at it, so without a bound a
/// million-character string used by thousands of cells makes an output that is a thousand times the
/// file; a string longer than a cell can hold is not one Excel wrote.
const MAX_CELL_CHARS: usize = 32_767;

/// Shared strings table.
#[derive(Debug, Clone, Default)]
pub struct SharedStrings {
    /// All strings in order
    strings: Vec<String>,
}

impl SharedStrings {
    /// Parse shared strings from XML content.
    pub fn parse(xml: &str) -> Result<Self> {
        let mut strings = Vec::new();
        let mut reader = crate::decode::reader_for(xml);
        // IMPORTANT: Don't trim text - preserve whitespace from xml:space="preserve" elements
        // Excel cells may contain significant leading/trailing spaces
        reader.config_mut().trim_text(false);

        let mut buf = Vec::new();
        let mut in_si = false;
        let mut in_t = false;
        let mut in_phonetic = false;
        let mut current_text = String::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(e)) => match e.name().local_name().as_ref() {
                    "si" => {
                        in_si = true;
                        current_text.clear();
                    }
                    // How the text is read aloud (ECMA-376 Part 1, 18.4.6), not the text.
                    "rPh" => in_phonetic = true,
                    "t" if in_si && !in_phonetic => {
                        in_t = true;
                    }
                    _ => {}
                },
                // An empty string is one of the table all the same.
                Ok(quick_xml::events::Event::Empty(e))
                    if e.name().local_name().as_ref() == "si" =>
                {
                    strings.push(String::new());
                }
                Ok(quick_xml::events::Event::Text(e)) if in_t => {
                    let text = decode_text_lossy(&e);
                    current_text.push_str(&text);
                }
                // quick-xml 0.40+ emits entity refs (&amp;, &#13;, …) as separate
                // events; without this arm every entity in a shared string vanishes.
                Ok(quick_xml::events::Event::GeneralRef(e)) if in_t => {
                    current_text.push_str(&resolve_general_ref(&e));
                }
                Ok(quick_xml::events::Event::End(e)) => match e.name().local_name().as_ref() {
                    "si" => {
                        // Collapse CR that re-entered via &#13;/&#xD; refs (Excel
                        // in-cell breaks); a CRLF pair arrives as two refs, so the
                        // whole accumulated string is normalized once here.
                        let mut text = decode_xstring(&current_text);
                        if let Some((end, _)) = text.char_indices().nth(MAX_CELL_CHARS) {
                            text.truncate(end);
                        }
                        strings.push(text);
                        in_si = false;
                    }
                    "rPh" => in_phonetic = false,
                    "t" => {
                        in_t = false;
                    }
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(Self { strings })
    }

    /// Get a string by index.
    pub fn get(&self, index: usize) -> Option<&str> {
        self.strings.get(index).map(|s| s.as_str())
    }

    /// Get the count of shared strings.
    #[allow(dead_code)]
    pub fn len(&self) -> usize {
        self.strings.len()
    }

    /// Check if empty.
    #[allow(dead_code)]
    pub fn is_empty(&self) -> bool {
        self.strings.is_empty()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_shared_strings() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="3">
    <si><t>Hello</t></si>
    <si><t>World</t></si>
    <si><t>Test</t></si>
</sst>"#;

        let ss = SharedStrings::parse(xml).unwrap();
        assert_eq!(ss.len(), 3);
        assert_eq!(ss.get(0), Some("Hello"));
        assert_eq!(ss.get(1), Some("World"));
        assert_eq!(ss.get(2), Some("Test"));
        assert_eq!(ss.get(3), None);
    }

    #[test]
    fn a_shared_string_is_kept_to_what_a_cell_can_hold() {
        // Excel's limit is 32,767 characters, counted in characters (here two-byte ones), and a
        // string at the limit is kept whole.
        let at_limit = "가".repeat(MAX_CELL_CHARS);
        let over = "가".repeat(MAX_CELL_CHARS + 10);
        let xml = format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{at_limit}</t></si><si><t>{over}</t></si></sst>"#
        );
        let ss = SharedStrings::parse(&xml).unwrap();
        assert_eq!(ss.get(0).unwrap().chars().count(), MAX_CELL_CHARS);
        assert_eq!(ss.get(1).unwrap().chars().count(), MAX_CELL_CHARS);
        assert_eq!(ss.get(1), Some(at_limit.as_str()));
    }

    #[test]
    fn how_a_string_is_read_aloud_is_not_its_text() {
        let xml = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>静岡県</t><rPh sb="0" eb="3"><t>シズオカケン</t></rPh><phoneticPr fontId="2"/></si><si><r><t>대한</t></r><rPh sb="0" eb="2"><t>윗</t></rPh><r><t>민국</t></r><rPh sb="2" eb="4"><t>주</t></rPh></si></sst>"#;
        let ss = SharedStrings::parse(xml).unwrap();
        assert_eq!(ss.get(0), Some("静岡県"));
        assert_eq!(ss.get(1), Some("대한민국"));
    }

    #[test]
    fn an_empty_string_keeps_its_place() {
        let xml = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t></si><si/><si><t>b</t></si></sst>"#;
        let ss = SharedStrings::parse(xml).unwrap();
        assert_eq!(ss.get(1), Some(""));
        assert_eq!(ss.get(2), Some("b"));
    }

    #[test]
    fn test_rich_text() {
        // Rich text with runs - note: t element must include any trailing spaces
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <si>
        <r><t>Hello</t></r>
        <r><t>World</t></r>
    </si>
</sst>"#;

        let ss = SharedStrings::parse(xml).unwrap();
        assert_eq!(ss.len(), 1);
        // Rich text runs are concatenated as-is
        assert_eq!(ss.get(0), Some("HelloWorld"));
    }

    #[test]
    fn test_malformed_shared_string_preserves_raw_entity_text() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <si><t>Hello &bogus; World</t></si>
</sst>"#;

        let ss = SharedStrings::parse(xml).unwrap();
        assert_eq!(ss.get(0), Some("Hello &bogus; World"));
    }

    #[test]
    fn test_shared_strings_mixed_entities_preserve_legitimate_and_malformed() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><t>A &amp; B &bogus; C</t></si>
</sst>"#;

        let table = SharedStrings::parse(xml).expect("parse succeeds");
        let s = table.get(0).expect("index 0 exists");
        assert_eq!(s, "A & B &bogus; C");
    }

    #[test]
    fn test_shared_strings_cr_character_refs_collapse_to_lf() {
        // Excel stores in-cell line breaks as &#13;&#10; (CRLF) or bare &#13;.
        // Under quick-xml 0.40+ these arrive as separate GeneralRef events, so
        // the CRLF pair must be collapsed at the flush point, not per-event.
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <si><t>line1&#13;&#10;line2&#13;line3&#xD;line4</t></si>
</sst>"#;

        let ss = SharedStrings::parse(xml).expect("parse succeeds");
        assert_eq!(ss.get(0), Some("line1\nline2\nline3\nline4"));
    }

    #[test]
    fn test_shared_strings_numeric_and_predefined_refs_round_trip() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <si><t>&#48;&#x30; &lt;a&gt; &amp; &quot;q&quot; &apos;p&apos;</t></si>
</sst>"#;

        let ss = SharedStrings::parse(xml).expect("parse succeeds");
        assert_eq!(ss.get(0), Some("00 <a> & \"q\" 'p'"));
    }
}
