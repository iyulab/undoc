//! What a workbook keeps beside a text — how it is read aloud, a notice for older versions — is not
//! part of the text.

use std::io::{Cursor, Write};

use undoc::{parse_bytes, Block};
use zip::write::SimpleFileOptions;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_2017: &str = "http://schemas.microsoft.com/office/2017/10/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";

#[test]
fn a_cell_and_its_comment_say_what_the_sheet_shows() {
    let relationships = |entries: &[(&str, &str)]| {
        let entries: String = entries
            .iter()
            .enumerate()
            .map(|(i, (kind, target))| {
                format!(r#"<Relationship Id="rId{i}" Type="{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(r#"<Relationships xmlns="{PACKAGE}/relationships">{entries}</Relationships>"#)
    };
    let of = |kind: &str| format!("{REL}/{kind}");
    let of_2017 = |kind: &str| format!("{REL_2017}/{kind}");
    let files = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            relationships(&[(&of("officeDocument"), "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="S" sheetId="1" r:id="rId0"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                (&of("worksheet"), "worksheets/sheet1.xml"),
                (&of_2017("person"), "persons/person.xml"),
            ]),
        ),
        (
            "xl/persons/person.xml",
            r#"<personList xmlns="t"><person displayName="Kim" id="{A}"/></personList>"#.into(),
        ),
        (
            "xl/sharedStrings.xml",
            format!(
                r#"<sst xmlns="{MAIN}"><si/><si><t>静岡県</t><rPh sb="0" eb="3"><t>シズオカケン</t></rPh></si></sst>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="s"><v>1</v></c><c r="B1" t="inlineStr"><is><r><t>削</t></r><r><t>除</t></r><rPh sb="0" eb="2"><t>サクジョ</t></rPh><phoneticPr fontId="1"/></is></c><c r="C1"><v>7</v></c></row></sheetData></worksheet>"#
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[
                (&of("comments"), "../comments1.xml"),
                (
                    &of_2017("threadedComment"),
                    "../threadedComments/threadedComment1.xml",
                ),
            ]),
        ),
        (
            "xl/comments1.xml",
            format!(
                r#"<comments xmlns="{MAIN}"><commentList><comment ref="A1" authorId="0"><text><t>[Threaded comment]

Your version of Excel allows you to read this threaded comment.

Comment:
    Which city?</t></text></comment><comment ref="B1" authorId="0"><text><r><t>Lee:</t></r><r><t xml:space="preserve">
sure?</t></r></text></comment></commentList></comments>"#
            ),
        ),
        (
            "xl/threadedComments/threadedComment1.xml",
            r#"<ThreadedComments xmlns="t"><threadedComment ref="A1" personId="{A}" id="{1}"><text>Which city?</text></threadedComment></ThreadedComments>"#.into(),
        ),
    ];
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, body) in files {
        zip.start_file(name, SimpleFileOptions::default()).unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    let doc = parse_bytes(&zip.finish().unwrap().into_inner()).unwrap();

    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!("no table");
    };
    let cells: Vec<_> = table.rows[0]
        .cells
        .iter()
        .map(|c| (c.plain_text(), c.comment.clone()))
        .collect();
    let expected = [
        ("静岡県", Some("Kim: Which city?")),
        ("削除", Some("Lee:\nsure?")),
        ("7", None),
    ];
    assert_eq!(
        cells,
        expected.map(|(text, comment)| (text.to_string(), comment.map(str::to_string)))
    );
}
