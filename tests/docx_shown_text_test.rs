//! What a Word document shows is what is read: list markers in their own format, text moved
//! away or deleted, symbol characters and equations.

use std::io::{Cursor, Write};

use undoc::render::{to_markdown, to_text, RenderOptions, RevisionHandling};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;

const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="제%1조"/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="ganada"/><w:lvlText w:val="%2)"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

fn docx(body: &str) -> Vec<u8> {
    docx_with(NUMBERING, "", body)
}

fn docx_with(numbering: &str, styles: &str, body: &str) -> Vec<u8> {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    let mut part = |name: &str, content: &str| {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    };
    part(
        "[Content_Types].xml",
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>"#,
    );
    part(
        "_rels/.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
    );
    part(
        "word/_rels/document.xml.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>"#,
    );
    part(
        "word/numbering.xml",
        &format!("<w:numbering {W}>{numbering}</w:numbering>"),
    );
    part(
        "word/styles.xml",
        &format!("<w:styles {W}>{styles}</w:styles>"),
    );
    part(
        "word/document.xml",
        &format!("<w:document {W}><w:body>{body}</w:body></w:document>"),
    );
    zip.finish().unwrap().into_inner()
}

fn item(level: u8, text: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
    )
}

fn text(body: &str) -> String {
    let doc = undoc::parse_bytes(&docx(body)).unwrap();
    to_text(&doc, &RenderOptions::default()).unwrap()
}

fn markdown(body: &str, handling: RevisionHandling) -> String {
    let doc = undoc::parse_bytes(&docx(body)).unwrap();
    to_markdown(
        &doc,
        &RenderOptions::default().with_revision_handling(handling),
    )
    .unwrap()
}

#[test]
fn list_items_carry_the_marker_the_document_shows() {
    let body = [
        item(0, "목적"),
        item(1, "정의"),
        item(1, "범위"),
        item(0, "시행"),
    ]
    .concat();
    let doc = undoc::parse_bytes(&docx(&body)).unwrap();
    let json: serde_json::Value = serde_json::from_str(&doc.to_json().unwrap()).unwrap();
    let markers: Vec<_> = json["sections"][0]["content"]
        .as_array()
        .unwrap()
        .iter()
        .map(|block| {
            let info = block
                .pointer("/Paragraph/list_info")
                .or_else(|| block.pointer("/paragraph/list_info"))
                .or_else(|| block.get("list_info"))
                .unwrap_or_else(|| panic!("no list item in {block}"));
            (
                info["marker_text"].as_str().unwrap().to_string(),
                info["list_type"].as_str().unwrap().to_string(),
                info["number"].as_u64().unwrap(),
            )
        })
        .collect();
    let expected = [("제1조", 1), ("가)", 1), ("나)", 2), ("제2조", 2)]
        .map(|(marker, number)| (marker.to_string(), "numbered".to_string(), number));
    assert_eq!(markers, expected);

    let text = text(&body);
    for line in ["제1조 목적", "  가) 정의", "  나) 범위", "제2조 시행"] {
        assert!(text.lines().any(|l| l == line), "{line:?} in {text}");
    }
}

#[test]
fn text_moved_away_is_not_text_of_the_document() {
    let body = r#"<w:p><w:r><w:t xml:space="preserve">Stays. </w:t></w:r><w:moveFrom w:id="1"><w:r><w:t>Moved.</w:t></w:r></w:moveFrom></w:p><w:p><w:moveTo w:id="2"><w:r><w:t>Moved.</w:t></w:r></w:moveTo></w:p>"#;
    assert_eq!(text(body).matches("Moved.").count(), 1);
    let accepted = markdown(body, RevisionHandling::AcceptAll);
    assert_eq!(accepted.matches("Moved.").count(), 1, "{accepted}");
    let rejected = markdown(body, RevisionHandling::RejectAll);
    assert!(rejected.contains("Stays. Moved."), "{rejected}");
    assert_eq!(rejected.matches("Moved.").count(), 1, "{rejected}");
}

#[test]
fn deleted_text_is_there_to_be_rejected_or_shown() {
    let body = r#"<w:p><w:r><w:t xml:space="preserve">Kept </w:t></w:r><w:del w:id="1"><w:r><w:delText>struck</w:delText></w:r></w:del></w:p>"#;
    assert!(!text(body).contains("struck"));
    assert!(!markdown(body, RevisionHandling::AcceptAll).contains("struck"));
    assert!(markdown(body, RevisionHandling::RejectAll).contains("Kept struck"));
    assert!(markdown(body, RevisionHandling::ShowMarkup).contains("~~struck~~"));
}

#[test]
fn an_item_moved_away_whole_uses_up_no_number() {
    let gone = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:moveFrom w:id="3"/></w:rPr></w:pPr><w:moveFrom w:id="4"><w:r><w:t>gone</w:t></w:r></w:moveFrom></w:p>"#;
    let shown = text(&format!("{}{gone}{}", item(0, "one"), item(0, "two")));
    assert!(shown.contains("제2조 two"), "{shown}");
    assert!(!shown.contains("gone"), "{shown}");
}

#[test]
fn symbols_and_equations_are_text() {
    let body = r#"<w:p><w:r><w:t xml:space="preserve">Angle </w:t></w:r><w:r><w:sym w:font="Symbol" w:char="F061"/></w:r><w:r><w:t xml:space="preserve"> done </w:t></w:r><w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r></w:p><w:p><w:r><w:t xml:space="preserve">Area </w:t></w:r><m:oMath><m:r><m:t>π</m:t></m:r><m:sSup><m:e><m:r><m:t>r</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></w:p><w:p><m:oMathPara><m:oMath><m:r><m:t>a&lt;b</m:t></m:r></m:oMath><m:oMath><m:r><m:t>c=d</m:t></m:r></m:oMath></m:oMathPara></w:p>"#;
    let shown = text(body);
    assert!(shown.contains("Angle α done ☑"), "{shown}");
    assert!(shown.contains("Area πr^2"), "{shown}");
    assert!(shown.contains("a<b\nc=d"), "{shown}");
}

/// A chapter heading, a section heading and a bulleted style, each numbered by its style.
const STYLED: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:pStyle w:val="Chapter"/><w:lvlText w:val="제%1장"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:pStyle w:val="Section"/><w:lvlText w:val="%1.%2"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>"#;
const STYLES: &str = r#"<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="heading 1"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Section"><w:name w:val="heading 2"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="1"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Appendix"><w:name w:val="Appendix"/><w:basedOn w:val="Section"/></w:style><w:style w:type="paragraph" w:styleId="Unnumbered"><w:name w:val="Unnumbered"/><w:basedOn w:val="Chapter"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Bullet"><w:name w:val="List Bullet"/><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>"#;

fn styled(style: &str, own: &str, text: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:pStyle w:val="{style}"/>{own}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
    )
}

fn parse_styled(body: &[String]) -> undoc::Document {
    undoc::parse_bytes(&docx_with(STYLED, STYLES, &body.concat())).unwrap()
}

#[test]
fn a_paragraph_is_numbered_by_its_style() {
    const OFF: &str = r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#;
    let doc = parse_styled(&[
        styled("Chapter", "", "총칙"),
        styled("Section", "", "목적"),
        // Based on a style the list is tied to: at that style's level.
        styled("Appendix", "", "정의"),
        // The number turned off, by the style and by the paragraph itself.
        styled("Unnumbered", "", "부칙"),
        styled("Chapter", OFF, "별표"),
        styled("Chapter", "", "보칙"),
        styled("Bullet", "", "하나"),
        styled("Bullet", "", "둘"),
    ]);
    assert_eq!(
        to_markdown(&doc, &RenderOptions::default()).unwrap().trim(),
        "# 제1장 총칙\n\n## 1.1 목적\n\n## 1.2 정의\n\n# 부칙\n\n# 별표\n\n# 제2장 보칙\n\n- 하나\n- 둘"
    );
    let text = to_text(&doc, &RenderOptions::default()).unwrap();
    let lines: Vec<_> = text.lines().filter(|l| !l.is_empty()).collect();
    assert_eq!(
        lines,
        [
            "제1장 총칙",
            "1.1 목적",
            "1.2 정의",
            "부칙",
            "별표",
            "제2장 보칙",
            "• 하나",
            "• 둘"
        ]
    );
}

#[test]
fn a_paragraph_is_numbered_by_its_own_properties_alone() {
    // What it had before a tracked change, and what a text box in it holds, are not its own.
    let changed = r#"<w:p><w:pPr><w:pPrChange w:id="1" w:author="a"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>본문</w:t></w:r></w:p>"#;
    let boxed = format!(
        r#"<w:p><w:r><w:t>그림</w:t></w:r><w:r><w:pict><w:txbxContent>{}</w:txbxContent></w:pict></w:r></w:p>"#,
        item(0, "상자")
    );
    let shown = text(&[changed.to_string(), boxed].concat());
    assert!(shown.lines().any(|l| l == "본문"), "{shown}");
    assert!(shown.lines().any(|l| l == "그림"), "{shown}");
    assert!(shown.contains("제1조 상자"), "{shown}");
}

#[test]
fn a_definition_that_names_a_numbering_style_has_the_levels_of_that_style() {
    let numbering = r#"<w:abstractNum w:abstractNumId="0"><w:numStyleLink w:val="Outline"/></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:styleLink w:val="Outline"/><w:lvl w:ilvl="0"><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;
    let doc = undoc::parse_bytes(&docx_with(numbering, "", &item(0, "Scope"))).unwrap();
    assert_eq!(
        to_text(&doc, &RenderOptions::default()).unwrap().trim(),
        "I. Scope"
    );
}
