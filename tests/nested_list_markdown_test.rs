//! A nested list must still be nested when a CommonMark reader reads the Markdown back.
//!
//! The fixture is LibreOffice Writer's DOCX export of `nested-ordered-and-bullet.html`
//! (beside it): a numbered list whose first item holds a bullet list, whose second item
//! holds a numbered list. A sub-item belongs to the item above it only when it is indented
//! to that item's content column -- three spaces under `1. ` -- so a fixed two-space step
//! ends the numbered list at its first sub-item and restarts it at `2.`.

use pulldown_cmark::{Event, Parser, Tag, TagEnd};

/// The list structure a CommonMark reader sees: `[` list `]`, `(` item `)`, and the text.
fn list_structure(md: &str) -> String {
    let mut out = String::new();
    for event in Parser::new(md) {
        match event {
            Event::Start(Tag::List(_)) => out.push('['),
            Event::End(TagEnd::List(_)) => out.push(']'),
            Event::Start(Tag::Item) => out.push('('),
            Event::End(TagEnd::Item) => out.push(')'),
            Event::Text(text) => out.push_str(&text),
            _ => {}
        }
    }
    out
}

#[test]
fn nested_lists_read_back_nested() {
    let md = undoc::to_markdown("tests/fixtures/lists/nested-ordered-and-bullet.docx").unwrap();

    assert_eq!(
        list_structure(&md),
        "[(Water levels[(North basin: stable)(South basin: rising[(Gauge 7)])])(Equipment)]After.",
        "{md}"
    );
}
