//! A worksheet's numbers come out as what their cells' formats say they are.

use std::io::{Cursor, Write};

use undoc::{parse_bytes, Block};
use zip::write::SimpleFileOptions;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";

/// The texts of a one-column sheet whose rows are `(format code, stored number)`, in a workbook
/// with these `workbookPr` attributes and this sheet name, written as XML. Returned with the name.
fn column(properties: &str, name: &str, cells: &[(&str, &str)]) -> (Vec<String>, String) {
    let relationships = |entries: &[(&str, &str, &str)]| {
        let entries: String = entries
            .iter()
            .map(|(id, kind, target)| {
                format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
            })
            .collect();
        format!(r#"<Relationships xmlns="{PACKAGE}/relationships">{entries}</Relationships>"#)
    };
    let (mut formats, mut styles, mut rows) = (String::new(), String::new(), String::new());
    for (i, (code, value)) in cells.iter().enumerate() {
        let (id, row) = (164 + i, i + 1);
        formats.push_str(&format!(r#"<numFmt numFmtId="{id}" formatCode="{code}"/>"#));
        styles.push_str(&format!(r#"<xf numFmtId="{id}"/>"#));
        rows.push_str(&format!(
            r#"<row r="{row}"><c r="A{row}" s="{i}"><v>{value}</v></c></row>"#
        ));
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
            relationships(&[("rId1", "officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><workbookPr {properties}/><sheets><sheet name="{name}" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[("rId1", "worksheet", "worksheets/sheet1.xml")]),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><numFmts>{formats}</numFmts><cellXfs>{styles}</cellXfs></styleSheet>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#),
        ),
    ];
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (path, content) in files {
        zip.start_file(path, SimpleFileOptions::default()).unwrap();
        zip.write_all(content.as_bytes()).unwrap();
    }
    let doc = parse_bytes(&zip.finish().unwrap().into_inner()).unwrap();
    let section = &doc.sections[0];
    let texts = section
        .content
        .iter()
        .filter_map(|block| match block {
            Block::Table(table) => Some(table),
            _ => None,
        })
        .flat_map(|table| &table.rows)
        .map(|row| row.cells[0].plain_text())
        .collect();
    (texts, section.name.clone().unwrap_or_default())
}

#[test]
fn times_and_percentages_are_written_as_the_sheet_means_them() {
    let (texts, _) = column(
        "",
        "S",
        &[
            ("h:mm", "0.7048611111111112"),
            ("[h]:mm", "1.1041666666666667"),
            ("yyyy-mm-dd", "46082"),
            ("0%", "0.25"),
            ("0.00", "0.25"),
        ],
    );
    assert_eq!(texts, ["16:55", "26:30", "2026-03-01", "25%", "0.25"]);
}

/// A word in quotes is text beside the number, whatever letters it has; in the file the quotes
/// are written as entities.
#[test]
fn a_quoted_word_in_a_format_is_not_a_part_of_a_date() {
    let (texts, _) = column(
        "",
        "S",
        &[("0 &quot;days&quot;", "12"), ("h&quot;시&quot;", "0.375")],
    );
    assert_eq!(texts, ["12", "09:00"]);
}

#[test]
fn a_workbook_that_counts_days_from_1904_gives_its_dates() {
    let cells = [("yyyy-mm-dd", "44620"), ("h:mm", "0.5")];
    let want = ["2026-03-01", "12:00"];
    assert_eq!(column(r#"date1904="1""#, "S", &cells).0, want);
    assert_eq!(column(r#"date1904="true""#, "S", &cells).0, want);
    assert_eq!(column(r#"date1904="0""#, "S", &cells).0[0], "2022-02-28");
}

#[test]
fn a_sheet_name_is_read_with_its_entities() {
    assert_eq!(column("", "Q&amp;A", &[("0", "1")]).1, "Q&A");
}
