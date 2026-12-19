//! Word 97 binary documents written by macOS `textutil -convert doc`.
//!
//! `textutil` writes a minimal Word 97 file: a non-complex document whose text sits in one
//! piece, a style sheet holding only `Normal`, and headings and list bullets carried as direct
//! formatting and literal characters rather than as styles or list tables. It pads every stream
//! to at least 4096 bytes, so none of them lives in the compound file's mini stream. The four
//! fixtures were produced on macOS from short HTML and RTF inputs; they cover Hangul text,
//! character formatting, a table, and a `WordDocument` stream spanning many sectors.

use std::path::Path;

/// The document as Markdown, with runs of blank lines collapsed to one: Markdown reads them the
/// same, and these tests are about what the document says.
fn markdown(name: &str) -> String {
    let path = Path::new("tests/fixtures/doc").join(name);
    let mut md = undoc::to_markdown(&path).unwrap_or_else(|e| panic!("{}: {e}", path.display()));
    while md.contains("\n\n\n") {
        md = md.replace("\n\n\n", "\n\n");
    }
    md
}

#[test]
fn hangul_text_is_read() {
    assert_eq!(
        markdown("textutil-short.doc").trim_end(),
        "**정비 지침**\n\n진동이 기준을 넘으면 베어링을 점검한다."
    );
}

#[test]
fn bold_and_italic_runs_are_kept() {
    assert_eq!(
        markdown("textutil-styled.doc").trim_end(),
        "Plain, **bold** and *italic* text.\n\nSecond paragraph."
    );
}

#[test]
fn a_table_is_read_with_its_surrounding_paragraphs() {
    assert_eq!(
        markdown("textutil-table.doc").trim_end(),
        "**Quarterly report**\n\n\
         Revenue rose in every region.\n\n\
         •\tNorth\n\n\
         •\tSouth\n\n\
         | Region | Q1 | Q2 |\n\
         | --- | --- | --- |\n\
         | North | 10 | 12 |\n\
         | South | 7 | 9 |\n\n\
         End of report."
    );
}

#[test]
fn a_long_document_keeps_every_paragraph() {
    let md = markdown("textutil-long.doc");
    let paragraphs: Vec<&str> = md.trim_end().split("\n\n").collect();
    assert_eq!(paragraphs.len(), 401, "a heading and 400 paragraphs");
    assert_eq!(paragraphs[0], "**Long document**");
    for (i, paragraph) in paragraphs[1..].iter().enumerate() {
        assert_eq!(
            *paragraph,
            format!(
                "Paragraph {} of a long document written to grow past the mini stream.",
                i + 1
            )
        );
    }
}
