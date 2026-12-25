//! A value read from a worksheet can be cited by its address, and a comment is not part of it.

use std::io::{Cursor, Write};

use undoc::render::{to_markdown, RenderOptions};
use undoc::{parse_bytes, Block, Document};
use zip::write::SimpleFileOptions;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";

/// A one-sheet workbook of inline strings, with a comments part.
fn workbook(rows: &str, comments: &[(&str, &str)]) -> Document {
    let relationships = |id: &str, kind: &str, target: &str| {
        format!(
            r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/></Relationships>"#
        )
    };
    let comments: String = comments
        .iter()
        .map(|(at, text)| {
            format!(r#"<comment ref="{at}" authorId="0"><text><t>{text}</t></text></comment>"#)
        })
        .collect();
    let files = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            relationships("rId1", "officeDocument", "xl/workbook.xml"),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships("rId1", "worksheet", "worksheets/sheet1.xml"),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships("rId1", "comments", "../comments1.xml"),
        ),
        (
            "xl/comments1.xml",
            format!(
                r#"<comments xmlns="{MAIN}"><authors><author>a</author></authors><commentList>{comments}</commentList></comments>"#
            ),
        ),
    ];
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, body) in files {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    parse_bytes(&zip.finish().unwrap().into_inner()).unwrap()
}

fn cell(at: &str, text: &str) -> String {
    format!(r#"<c r="{at}" t="inlineStr"><is><t>{text}</t></is></c>"#)
}

#[test]
fn a_value_and_its_comment_are_told_apart_and_addressed() {
    let rows = format!(
        r#"<row r="5">{}{}</row><row r="9">{}{}</row>"#,
        cell("C5", "Valve"),
        cell("D5", "Count"),
        cell("C9", "V-11"),
        cell("D9", "4")
    );
    let doc = workbook(&rows, &[("C9", "check this"), ("B12", "on an empty cell")]);

    let json: serde_json::Value = serde_json::from_str(&doc.to_json().unwrap()).unwrap();
    let text = json.to_string();
    assert!(!text.contains("[Comment"), "{text}");
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!("no table");
    };
    let numbers: Vec<_> = table.rows.iter().map(|r| r.sheet_row).collect();
    assert_eq!(numbers, [Some(5), Some(9), Some(12)]);
    let v11 = &table.rows[1].cells[2];
    assert_eq!(v11.plain_text(), "V-11");
    assert_eq!(v11.comment.as_deref(), Some("check this"));
    assert_eq!(
        table.rows[2].cells[1].comment.as_deref(),
        Some("on an empty cell")
    );
    assert_eq!(table.to_csv(), ",,Valve,Count\r\n,,V-11,4\r\n,,,\r\n");

    let markdown = to_markdown(&doc, &RenderOptions::default()).unwrap();
    assert!(
        markdown.contains(r"V-11 *\[Comment: check this\]*"),
        "{markdown}"
    );
    assert!(doc.plain_text().contains("V-11 [Comment: check this]"));
}

#[test]
fn a_cell_says_its_column_and_an_error_says_it_is_one() {
    let rows = format!(
        r##"<row r="2">{}<c r="D2" t="e"><v>#REF!</v></c><c r="E2"><v>128.61368999999999</v></c></row>"##,
        cell("B2", "Pump"),
    );
    let doc = workbook(&rows, &[]);
    let json: serde_json::Value = serde_json::from_str(&doc.to_json().unwrap()).unwrap();
    let text = json.to_string();
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!("no table");
    };
    let cells: Vec<_> = table.rows[0]
        .cells
        .iter()
        .map(|c| (c.sheet_column.unwrap(), c.plain_text(), c.is_error))
        .collect();
    let expected = [
        (1, "", false),
        (2, "Pump", false),
        (3, "", false),
        (4, "#REF!", true),
        (5, "128.61369", false),
    ];
    assert_eq!(cells, expected.map(|(n, t, e)| (n, t.to_string(), e)));
    assert_eq!(
        table.rows[0].cells[4].number,
        "128.61368999999999".parse().ok()
    );
    assert!(text.contains(r#""sheet_column":4"#), "{text}");
    assert_eq!(text.matches(r#""is_error":true"#).count(), 1, "{text}");
}
