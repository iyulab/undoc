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
    workbook_with_formats(rows, comments, &[])
}

/// The same, its cells of style `n` under the `n`th of `formats`.
fn workbook_with_formats(rows: &str, comments: &[(&str, &str)], formats: &[&str]) -> Document {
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
    let (mut codes, mut styles) = (String::new(), String::new());
    for (i, code) in formats.iter().enumerate() {
        let id = 164 + i;
        // An element without content is written either way.
        codes += &match i % 2 {
            0 => format!(r#"<numFmt numFmtId="{id}" formatCode="{code}"/>"#),
            _ => format!(r#"<numFmt numFmtId="{id}" formatCode="{code}"></numFmt>"#),
        };
        styles += &format!(r#"<xf numFmtId="{id}"/>"#);
    }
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
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><numFmts>{codes}</numFmts><cellXfs>{styles}</cellXfs></styleSheet>"#
            ),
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

/// The text keeps the digits a format rounds off; what is seen in the sheet is told beside it, and
/// only where the two differ.
#[test]
fn a_cell_says_what_the_sheet_shows_where_its_text_does_not() {
    let formats = [
        "0.0%",
        "#,##0",
        "0.00;[Red](0.00)",
        "yyyy/m/d",
        "General",
        "d-mmm",
        "mmm-yy",
    ];
    let cells = [
        (0, "0.869166666666667", "86.9166666666667%", Some("86.9%")),
        (1, "15230.5", "15,230.5", Some("15,231")),
        (1, "3500", "3,500", None),
        (2, "-2.5399999999999999E-2", "(0.0254)", Some("(0.03)")),
        (3, "46082", "2026-03-01", None),
        (4, "0.333333333333333", "0.333333333333333", None),
        (5, "45421", "2024-05-09", Some("9-May")),
        (6, "39326", "2007-09", Some("Sep-07")),
    ];
    let row: String = cells
        .iter()
        .map(|(style, value, ..)| format!(r#"<c s="{style}"><v>{value}</v></c>"#))
        .collect();
    let doc = workbook_with_formats(&format!(r#"<row r="1">{row}</row>"#), &[], &formats);
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!("no table");
    };
    let read: Vec<_> = table.rows[0]
        .cells
        .iter()
        .map(|c| (c.plain_text(), c.displayed.as_deref()))
        .collect();
    assert_eq!(
        read,
        cells.map(|(_, _, text, shown)| (text.to_string(), shown))
    );

    let json = doc.to_json().unwrap();
    assert_eq!(json.matches("\"displayed\"").count(), 5, "{json}");
}

/// A character XML cannot hold is written `_xHHHH_` in a workbook, a line end saved as CR LF with
/// it: the text is the character, wherever a cell's or a comment's text is written.
#[test]
fn an_escaped_character_in_a_cell_or_a_comment_is_the_character() {
    let doc = workbook(
        concat!(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t>School_x000D_&#10;number</t></is></c>"#,
            r#"<c r="B1" t="str"><f>A1</f><v>Noise_x000D_3 times</v></c>"#,
            r#"<c r="C1" t="inlineStr"><is><t>as is _x005F_x000D_</t></is></c></row>"#
        ),
        &[("A1", "Asked_x000D_&#10;again")],
    );
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!("no table");
    };
    let cells = &table.rows[0].cells;
    let texts: Vec<String> = cells.iter().map(|c| c.plain_text()).collect();
    assert_eq!(texts, ["School\nnumber", "Noise\n3 times", "as is _x000D_"]);
    assert_eq!(cells[0].comment.as_deref(), Some("Asked\nagain"));
}

/// A format can put words around a text or hide it, as it can a number.
#[test]
fn a_text_under_a_format_says_what_the_sheet_shows() {
    let formats = ["&quot;No. &quot;@", ";;;", "0.00", "@", "@\\ \\ "];
    let row: String = (0..formats.len())
        .map(|style| format!(r#"<c s="{style}" t="inlineStr"><is><t>A-1</t></is></c>"#))
        .collect();
    let doc = workbook_with_formats(&format!(r#"<row r="1">{row}</row>"#), &[], &formats);
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!("no table");
    };
    let cells = &table.rows[0].cells;
    assert!(cells.iter().all(|c| c.plain_text() == "A-1"));
    let shown: Vec<_> = cells.iter().map(|c| c.displayed.as_deref()).collect();
    assert_eq!(shown, [Some("No. A-1"), Some(""), None, None, None]);
}
