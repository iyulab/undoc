//! What a document holds but does not show -- hidden text, sheets and slides -- is read and
//! marked, left out of what is rendered, and counted.

use std::io::{Cursor, Write};

use undoc::model::{Block, HiddenContent, Visibility};
use undoc::render::{to_markdown, to_text, RenderOptions};
use undoc::{parse_bytes, Document};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn package(parts: &[(&str, String)]) -> Vec<u8> {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, content) in parts {
        zip.start_file(*name, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

fn relationships(targets: &[(&str, &str)]) -> String {
    let each: String = targets
        .iter()
        .enumerate()
        .map(|(i, (kind, target))| {
            format!(
                r#"<Relationship Id="rId{}" Type="{REL}/{kind}" Target="{target}"/>"#,
                i + 1
            )
        })
        .collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{each}</Relationships>"#
    )
}

fn content_types(part: &str, kind: &str) -> String {
    format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="{part}" ContentType="application/vnd.openxmlformats-officedocument.{kind}.main+xml"/></Types>"#
    )
}

const STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"/>
<w:style w:type="paragraph" w:styleId="Secret"><w:rPr><w:vanish/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="SecretToo"><w:basedOn w:val="Secret"/></w:style>
<w:style w:type="character" w:styleId="Veiled"><w:rPr><w:vanish/></w:rPr></w:style>"#;

const NUMBERING: &str = r#"<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>"#;

fn docx(body: &str) -> Document {
    let bytes = package(&[
        (
            "[Content_Types].xml",
            content_types("/word/document.xml", "wordprocessingml.document"),
        ),
        (
            "_rels/.rels",
            relationships(&[("officeDocument", "word/document.xml")]),
        ),
        (
            "word/_rels/document.xml.rels",
            relationships(&[
                ("styles", "styles.xml"),
                ("numbering", "numbering.xml"),
                ("footnotes", "footnotes.xml"),
                ("header", "header1.xml"),
            ]),
        ),
        (
            "word/styles.xml",
            format!("<w:styles {W}>{STYLES}</w:styles>"),
        ),
        (
            "word/numbering.xml",
            format!("<w:numbering {W}>{NUMBERING}</w:numbering>"),
        ),
        (
            "word/footnotes.xml",
            // A note is written whether or not something refers to it: only where one does.
            format!(
                "<w:footnotes {W}>{}</w:footnotes>",
                if body.contains("footnoteReference") {
                    format!(
                        r#"<w:footnote w:id="1"><w:p>{}{}</w:p></w:footnote>"#,
                        run("note"),
                        hidden(" veiled")
                    )
                } else {
                    String::new()
                }
            ),
        ),
        (
            "word/header1.xml",
            format!(
                r#"<w:hdr {W}><w:p>{}{}</w:p></w:hdr>"#,
                run("head"),
                hidden(" veiled")
            ),
        ),
        (
            "word/document.xml",
            format!("<w:document {W}><w:body>{body}</w:body></w:document>"),
        ),
    ]);
    parse_bytes(&bytes).unwrap()
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn hidden(text: &str) -> String {
    format!(r#"<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn para(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn md(doc: &Document) -> String {
    to_markdown(doc, &RenderOptions::default()).unwrap()
}

fn md_all(doc: &Document) -> String {
    to_markdown(doc, &RenderOptions::default().with_include_hidden(true)).unwrap()
}

fn characters(doc: &Document) -> usize {
    doc.hidden_content().characters
}

#[test]
fn hidden_text_is_left_out_counted_and_kept_on_request() {
    let doc = docx(&para(
        &[run("shown "), hidden("secret "), run("shown")].concat(),
    ));
    assert_eq!(md(&doc), "shown shown");
    assert_eq!(
        to_text(&doc, &RenderOptions::default()).unwrap().trim(),
        "shown shown"
    );
    assert_eq!(doc.plain_text().trim(), "shown shown");
    assert_eq!(md_all(&doc), "shown secret shown");
    assert_eq!(
        doc.hidden_content(),
        HiddenContent {
            characters: 7,
            ..HiddenContent::default()
        }
    );
    // JSON has it, marked.
    let json: serde_json::Value = serde_json::from_str(&doc.to_json().unwrap()).unwrap();
    let marked = serde_json::to_string(&json).unwrap();
    assert!(marked.contains(r#""hidden":true"#), "{marked}");
    assert!(marked.contains("secret"), "{marked}");
}

#[test]
fn a_style_hides_text_and_a_run_can_show_it_again() {
    let styled = |id: &str, content: &str| {
        format!(r#"<w:p><w:pPr><w:pStyle w:val="{id}"/></w:pPr>{content}</w:p>"#)
    };
    let shown_again =
        r#"<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>back</w:t></w:r>"#.to_string();
    let veiled = r#"<w:r><w:rPr><w:rStyle w:val="Veiled"/></w:rPr><w:t>veiled</w:t></w:r>"#;
    let doc = docx(
        &[
            styled("Secret", &run("one")),
            styled("SecretToo", &(run("two") + &shown_again)),
            para(&(run("three") + veiled)),
        ]
        .concat(),
    );
    assert_eq!(md(&doc), "back\n\nthree");
    assert_eq!(characters(&doc), "onetwoveiled".len());
}

#[test]
fn formatting_text_had_before_a_tracked_change_does_not_hide_it() {
    let doc = docx(&para(
        r#"<w:r><w:rPr><w:rPrChange w:id="1" w:author="a"><w:rPr><w:vanish/><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>shown</w:t></w:r>"#,
    ));
    assert_eq!(md(&doc), "shown");
    assert!(doc.hidden_content().is_empty());
}

#[test]
fn a_paragraph_hidden_whole_is_no_paragraph_and_uses_up_no_number() {
    let item = |mark: &str, content: &str| {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>{mark}</w:pPr>{content}</w:p>"#
        )
    };
    let doc = docx(
        &[
            item("", &run("first")),
            item("<w:rPr><w:vanish/></w:rPr>", &hidden("secret")),
            item("", &run("second")),
        ]
        .concat(),
    );
    let text = to_text(&doc, &RenderOptions::default()).unwrap();
    assert_eq!(
        text.lines().filter(|l| !l.is_empty()).collect::<Vec<_>>(),
        ["1. first", "2. second"]
    );
}

#[test]
fn hidden_text_in_tables_notes_headers_and_text_boxes_is_left_out() {
    let cell = |content: &str| format!("<w:tc>{}</w:tc>", para(content));
    let body = [
        para(&(run("body") + r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#)),
        format!(
            "<w:tbl><w:tr>{}{}</w:tr></w:tbl>",
            cell(&run("a")),
            cell(&(run("b") + &hidden("veiled")))
        ),
        para(&format!(
            "<w:r><w:pict><w:txbxContent>{}</w:txbxContent></w:pict></w:r>",
            para(&(run("box") + &hidden("veiled")))
        )),
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rId4"/></w:sectPr>"#.to_string(),
    ]
    .concat();
    let doc = docx(&body);
    let options = RenderOptions::default().with_include_headers_footers(true);
    let shown = to_markdown(&doc, &options).unwrap();
    for text in ["body", "note", "| a | b |", "box", "head"] {
        assert!(shown.contains(text), "{text}: {shown}");
    }
    assert!(!shown.contains("veiled"), "{shown}");
    let all = to_markdown(&doc, &options.with_include_hidden(true)).unwrap();
    assert_eq!(all.matches("veiled").count(), 4, "{all}");
}

#[test]
fn a_table_whose_text_is_all_hidden_is_not_an_empty_table() {
    let doc = docx(
        &[
            para(&run("before")),
            format!(
                "<w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>",
                para(&hidden("veiled"))
            ),
            para(&run("after")),
        ]
        .concat(),
    );
    assert_eq!(md(&doc), "before\n\nafter");
}

#[test]
fn a_note_referred_to_from_hidden_text_only_is_hidden_with_it() {
    let reference = r#"<w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="1"/></w:r>"#;
    let doc = docx(&para(&(run("body") + reference)));
    assert_eq!(md(&doc), "body");
    assert!(md_all(&doc).contains("body[^1]"), "{}", md_all(&doc));
}

/// Sheets of one cell each, named and filled with `(name, state)`.
fn xlsx(sheets: &[(&str, &str)]) -> Vec<u8> {
    let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let listed: String = sheets
        .iter()
        .enumerate()
        .map(|(i, (name, state))| {
            format!(
                r#"<sheet name="{name}" sheetId="{0}" {state} r:id="rId{0}"/>"#,
                i + 1
            )
        })
        .collect();
    let paths: Vec<String> = (1..=sheets.len())
        .map(|n| format!("worksheets/sheet{n}.xml"))
        .collect();
    let mut parts = vec![
        (
            "[Content_Types].xml",
            content_types("/xl/workbook.xml", "spreadsheetml.sheet"),
        ),
        (
            "_rels/.rels",
            relationships(&[("officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(
                &paths
                    .iter()
                    .map(|p| ("worksheet", p.as_str()))
                    .collect::<Vec<_>>(),
            ),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{ns}" xmlns:r="{REL}"><sheets>{listed}</sheets></workbook>"#
            ),
        ),
    ];
    let full: Vec<String> = paths.iter().map(|p| format!("xl/{p}")).collect();
    for (path, (name, _)) in full.iter().zip(sheets) {
        parts.push((
            path,
            format!(
                r#"<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>in {name}</t></is></c></row></sheetData></worksheet>"#
            ),
        ));
    }
    package(&parts)
}

#[test]
fn hidden_sheets_are_marked_and_left_out() {
    let doc = parse_bytes(&xlsx(&[
        ("Lists", r#"state="hidden""#),
        ("Report", r#"state="visible""#),
        ("Internal", r#"state="veryHidden""#),
    ]))
    .unwrap();
    let states: Vec<Visibility> = doc.sections.iter().map(|s| s.visibility).collect();
    assert_eq!(
        states,
        [
            Visibility::Hidden,
            Visibility::Visible,
            Visibility::VeryHidden
        ]
    );
    let shown = md(&doc);
    // The first sheet that shows opens the output: nothing separates it from what is not there.
    assert!(shown.starts_with("## Report"), "{shown}");
    assert!(shown.contains("in Report"), "{shown}");
    assert!(
        !shown.contains("Lists") && !shown.contains("Internal") && !shown.contains("---\n\n"),
        "{shown}"
    );
    let all = md_all(&doc);
    assert!(all.contains("in Lists") && all.contains("in Internal"));
    assert_eq!(doc.hidden_content().sections, 2);
    assert_eq!(doc.hidden_content().characters, 0);
    let json = doc.to_json().unwrap();
    assert!(json.contains("very_hidden") && json.contains("in Internal"));
}

#[test]
fn a_streamed_section_renders_as_the_same_section_of_the_document() {
    use std::collections::HashMap;
    use undoc::render::render_section_to_string;

    let doc = parse_bytes(&xlsx(&[
        ("Lists", r#"state="hidden""#),
        ("Report", ""),
        ("More", ""),
    ]))
    .unwrap();
    let options = RenderOptions::default();
    let mut out = String::new();
    let mut follows = false;
    for (i, section) in doc.sections.iter().enumerate() {
        out +=
            &render_section_to_string(section, i, follows, doc.format, &options, &HashMap::new());
        follows |= section.visibility.is_visible();
    }
    assert_eq!(out.trim(), md(&doc));
}

fn pptx(slides: &[(&str, &str)]) -> Vec<u8> {
    let shapes: Vec<String> = slides.iter().map(|(_, text)| shape("", text)).collect();
    let slides: Vec<(&str, &str)> = slides
        .iter()
        .zip(&shapes)
        .map(|((show, _), shape)| (*show, shape.as_str()))
        .collect();
    pptx_of(&slides)
}

/// A shape of a slide with `text`, and `properties` on what names it.
fn shape(properties: &str, text: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body" {properties}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

/// A deck of slides, each with its attributes and what its shape tree holds.
fn pptx_of(slides: &[(&str, &str)]) -> Vec<u8> {
    let p = "http://schemas.openxmlformats.org/presentationml/2006/main";
    let a = "http://schemas.openxmlformats.org/drawingml/2006/main";
    let ids: String = (1..=slides.len())
        .map(|n| format!(r#"<p:sldId id="{}" r:id="rId{n}"/>"#, 255 + n))
        .collect();
    let paths: Vec<String> = (1..=slides.len())
        .map(|n| format!("slides/slide{n}.xml"))
        .collect();
    let full: Vec<String> = paths.iter().map(|p| format!("ppt/{p}")).collect();
    let mut parts = vec![
        (
            "[Content_Types].xml",
            content_types("/ppt/presentation.xml", "presentationml.presentation"),
        ),
        (
            "_rels/.rels",
            relationships(&[("officeDocument", "ppt/presentation.xml")]),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            relationships(
                &paths
                    .iter()
                    .map(|p| ("slide", p.as_str()))
                    .collect::<Vec<_>>(),
            ),
        ),
        (
            "ppt/presentation.xml",
            format!(
                r#"<p:presentation xmlns:p="{p}" xmlns:r="{REL}"><p:sldIdLst>{ids}</p:sldIdLst></p:presentation>"#
            ),
        ),
    ];
    for (path, (show, tree)) in full.iter().zip(slides) {
        parts.push((
            path,
            format!(
                r#"<?xml version="1.0"?><p:sld xmlns:a="{a}" xmlns:p="{p}" {show}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld></p:sld>"#
            ),
        ));
    }
    package(&parts)
}

#[test]
fn shapes_that_are_not_displayed_are_left_out() {
    let cell = |text: &str| {
        format!(
            "<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></a:txBody></a:tc>"
        )
    };
    let table = format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="T" hidden="1"/></p:nvGraphicFramePr><a:graphic><a:graphicData><a:tbl><a:tr>{}{}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#,
        cell("celled"),
        cell("in")
    );
    let tree = [
        shape("", "before"),
        shape(r#"hidden="1""#, "veiled"),
        shape(r#"hidden="0""#, "between"),
        format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="G" hidden="true"/></p:nvGrpSpPr>{}</p:grpSp>"#,
            shape("", "grouped")
        ),
        table,
        shape("", "after"),
    ]
    .concat();
    let doc = parse_bytes(&pptx_of(&[("", &tree)])).unwrap();
    assert_eq!(md(&doc), "## Slide 1\n\nbefore\n\nbetween\n\nafter");
    assert_eq!(characters(&doc), "veiledgroupedcelledin".len());
    let all = md_all(&doc);
    for text in ["veiled", "grouped", "celled"] {
        assert!(all.contains(text), "{all}");
    }
}

#[test]
fn a_drawing_that_is_not_displayed_is_left_out() {
    let drawing = |hidden: &str, inside: &str| {
        format!(
            r#"<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:docPr id="1" name="D" {hidden}/>{inside}</wp:anchor></w:drawing></w:r>"#
        )
    };
    let text_box = |text: &str| format!("<w:txbxContent>{}</w:txbxContent>", para(&run(text)));
    let picture = |id: &str| {
        format!(
            r#"<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="{id}"/>"#
        )
    };
    let doc = docx(&para(
        &[
            run("text"),
            drawing(r#"hidden="1""#, &text_box("veiled")),
            drawing("", &text_box("boxed")),
            drawing(r#"hidden="1""#, &picture("veiled1")),
            drawing("", &picture("shown1")),
        ]
        .concat(),
    ));
    let shown = md(&doc);
    assert!(
        shown.contains("text") && shown.contains("boxed") && shown.contains("shown1"),
        "{shown}"
    );
    assert!(!shown.contains("veiled"), "{shown}");
    assert_eq!(doc.hidden_content().images, 1);
    assert_eq!(characters(&doc), "veiled".len());
}

/// Hidden, like bold and italic, is a toggle property: set by both styles, it is off.
#[test]
fn a_style_within_a_style_turns_a_toggle_back() {
    let styled = |text: &str, more: &str| {
        format!(
            r#"<w:r><w:rPr><w:rStyle w:val="Veiled"/>{more}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#
        )
    };
    let paragraph = |style: &str, content: &str| {
        format!(r#"<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{content}</w:p>"#)
    };
    let body = [
        paragraph("Normal", &(run("one ") + &styled("veiled", ""))),
        // What the text sets itself is not toggled.
        paragraph(
            "Secret",
            &(run("veiled ") + &styled("two", "") + &styled("veiled", "<w:vanish/>")),
        ),
    ]
    .concat();
    assert_eq!(md(&docx(&body)), "one \n\ntwo");
    let in_a_cell = format!("<w:tbl><w:tr><w:tc>{body}</w:tc></w:tr></w:tbl>");
    let shown = md(&docx(&in_a_cell));
    assert!(
        shown.contains("two") && !shown.contains("veiled"),
        "{shown}"
    );
}

#[test]
fn slides_the_show_passes_over_are_marked_and_left_out() {
    let doc = parse_bytes(&pptx(&[
        ("", "opening"),
        (r#"show="0""#, "backup"),
        (r#"show="1""#, "closing"),
    ]))
    .unwrap();
    assert_eq!(doc.sections[1].visibility, Visibility::Hidden);
    let shown = md(&doc);
    assert!(
        shown.contains("opening") && shown.contains("closing") && !shown.contains("backup"),
        "{shown}"
    );
    assert!(md_all(&doc).contains("backup"));
    assert_eq!(doc.hidden_content().sections, 1);
    // The slides keep their numbers.
    let marked = to_markdown(
        &doc,
        &RenderOptions::default().with_section_markers(undoc::SectionMarkerStyle::Comment),
    )
    .unwrap();
    assert!(
        marked.contains("<!-- slide 3") && !marked.contains("<!-- slide 2"),
        "{marked}"
    );
}

#[test]
fn a_document_with_nothing_hidden_says_nothing_of_it() {
    let doc = docx(&para(&run("shown")));
    assert!(doc.hidden_content().is_empty());
    let json = doc.to_json().unwrap();
    assert!(
        !json.contains("hidden") && !json.contains("visibility"),
        "{json}"
    );
    assert!(matches!(doc.sections[0].content[0], Block::Paragraph(_)));
}
