//! Comments people left on a Word document's text are part of what is read.

use std::io::{Cursor, Write};

use undoc::model::{Block, Comment};
use undoc::render::{to_json, to_markdown, to_text, JsonFormat, RenderOptions};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

const BODY: &str = r#"<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Due Friday</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t>, or later.</w:t></w:r><w:r><w:commentReference w:id="10"/></w:r><w:r><w:commentReference w:id="2"/></w:r><w:r><w:commentReference w:id="3"/></w:r></w:p>"#;

const COMMENTS: &str = r#"<w:comment w:id="0" w:author="Reviewer &amp; Co"><w:p><w:r><w:annotationRef/></w:r><w:r><w:t>Which</w:t></w:r></w:p><w:p><w:r><w:t>Friday?</w:t></w:r></w:p></w:comment><w:comment w:id="10" w:author="Second"><w:p><w:r><w:t>Tenth</w:t></w:r></w:p></w:comment><w:comment w:id="2"><w:p><w:r><w:t>One line</w:t><w:br/><w:t>and another</w:t></w:r></w:p></w:comment><w:comment w:id="3" w:author="Nobody"><w:p/></w:comment>"#;

fn document() -> undoc::Document {
    document_of(BODY)
}

fn document_of(body: &str) -> undoc::Document {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
                .to_string(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#
                .to_string(),
        ),
        (
            "word/document.xml",
            format!("<w:document {W}><w:body>{body}</w:body></w:document>"),
        ),
        (
            "word/comments.xml",
            format!("<w:comments {W}>{COMMENTS}</w:comments>"),
        ),
    ] {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    undoc::parse_bytes(&zip.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn comments_are_notes_where_the_commented_text_ends() {
    let md = to_markdown(&document(), &RenderOptions::default()).unwrap();
    assert!(md.contains("Due Friday[^c0], or later.[^c10][^c2]"), "{md}");
    let first = md.find("[^c0]: Comment by Reviewer & Co: Which Friday?\n");
    let second = md.find("[^c2]: Comment: One line and another\n");
    let tenth = md.find("[^c10]: Comment by Second: Tenth");
    assert!(
        first.is_some() && first < second && second < tenth,
        "in the order of their numbers: {md}"
    );
    assert!(!md.contains("c3"), "a comment without text is none: {md}");
}

#[test]
fn plain_text_has_the_comments() {
    let text = to_text(&document(), &RenderOptions::default()).unwrap();
    assert!(
        text.contains("Comment by Reviewer & Co: Which Friday?"),
        "{text}"
    );
}

#[test]
fn comments_can_be_left_out() {
    let options = RenderOptions::default().with_include_comments(false);
    assert_eq!(
        to_markdown(&document(), &options).unwrap().trim(),
        "Due Friday, or later."
    );
    assert_eq!(
        to_text(&document(), &options).unwrap().trim(),
        "Due Friday, or later."
    );
}

#[test]
fn the_model_and_the_json_tell_a_comment_from_a_footnote() {
    let doc = document();
    let comments: Vec<_> = doc.sections[0]
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Note { label, comment, .. } => Some((label.as_str(), comment.clone())),
            _ => None,
        })
        .collect();
    let by = |name: &str| {
        Some(Comment {
            author: Some(name.to_string()),
        })
    };
    assert_eq!(
        comments,
        [
            ("c0", by("Reviewer & Co")),
            ("c2", Some(Comment { author: None })),
            ("c10", by("Second")),
        ]
    );
    let json = to_json(&doc, JsonFormat::Compact).unwrap();
    assert!(json.contains(r#""comment":{"author":"Second"}"#), "{json}");
}

/// Leaving comments out leaves out nothing else, and brings back nothing that was left out.
#[test]
fn a_cell_without_its_comments_is_otherwise_the_same() {
    let doc = document_of(
        r#"<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Total</w:t></w:r><w:r><w:commentReference w:id="0"/></w:r><w:del w:id="7"><w:r><w:delText>41</w:delText></w:r></w:del><w:ins w:id="8"><w:r><w:t> 42</w:t></w:r></w:ins><w:r><w:rPr><w:vanish/></w:rPr><w:t>secret</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
    );
    let with = to_text(&doc, &RenderOptions::default()).unwrap();
    assert!(with.contains("Total[^c0] 42 "), "{with}");
    let options = RenderOptions::default().with_include_comments(false);
    let without = to_text(&doc, &options).unwrap();
    assert!(without.contains("| Total 42 |"), "{without}");
}
