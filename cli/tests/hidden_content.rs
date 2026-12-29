//! What a workbook hides stays out of what the commands write, is reported on standard error,
//! and is written with `--include-hidden`.

use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, Output};

const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A workbook whose first sheet, «Lists», is hidden and whose others are not.
fn workbook(dir: &Path) -> PathBuf {
    let rel = |id: usize, kind: &str, target: &str| {
        format!(r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
    };
    let rels = |each: String| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{each}</Relationships>"#
        )
    };
    let sheet = |text: &str| {
        format!(
            r#"<worksheet xmlns="{NS}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{text}</t></is></c></row></sheetData></worksheet>"#
        )
    };
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>"#.to_string()),
        ("_rels/.rels", rels(rel(1, "officeDocument", "xl/workbook.xml"))),
        (
            "xl/_rels/workbook.xml.rels",
            rels((1..=3).map(|n| rel(n, "worksheet", &format!("worksheets/sheet{n}.xml"))).collect()),
        ),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets><sheet name="Lists" sheetId="1" state="hidden" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/><sheet name="More" sheetId="3" r:id="rId3"/></sheets></workbook>"#)),
        ("xl/worksheets/sheet1.xml", sheet("secret")),
        ("xl/worksheets/sheet2.xml", sheet("figures")),
        ("xl/worksheets/_rels/sheet2.xml.rels", rels(rel(1, "comments", "../comments1.xml"))),
        ("xl/comments1.xml", format!(r#"<comments xmlns="{NS}"><authors><author>Fixture</author></authors><commentList><comment ref="A1" authorId="0"><text><t>TEST COMMENT</t></text></comment></commentList></comments>"#)),
        ("xl/worksheets/sheet3.xml", sheet("rest")),
    ];
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, body) in parts {
        zip.start_file(name, options).unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    let path = dir.join("book.xlsx");
    std::fs::write(&path, zip.finish().unwrap().into_inner()).unwrap();
    path
}

fn undoc(args: &[&str]) -> Output {
    let out = Command::new(env!("CARGO_BIN_EXE_undoc"))
        .arg("--no-update-check")
        .args(args)
        .output()
        .unwrap();
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr)
    );
    out
}

fn stdout(out: &Output) -> String {
    String::from_utf8(out.stdout.clone()).unwrap()
}

fn reported(out: &Output) -> bool {
    String::from_utf8_lossy(&out.stderr).contains("Left out hidden content: 1 sheet or slide")
}

#[test]
fn hidden_sheets_stay_out_and_are_reported() {
    let dir = tempfile::tempdir().unwrap();
    let book = workbook(dir.path());
    let book = book.to_str().unwrap();
    for command in ["markdown", "text", "tables"] {
        let out = undoc(&[command, book]);
        let written = stdout(&out);
        assert!(written.contains("figures"), "{command}: {written}");
        assert!(!written.contains("secret"), "{command}: {written}");
        assert!(reported(&out), "{command}");

        let all = undoc(&[command, book, "--include-hidden"]);
        assert!(stdout(&all).contains("secret"), "{command}");
        assert!(!reported(&all), "{command}");
    }
    // A table keeps the number its sheet has in the workbook.
    let tables = dir.path().join("tables");
    undoc(&["tables", book, "-o", tables.to_str().unwrap()]);
    assert!(tables.join("s2-t1.csv").exists() && !tables.join("s1-t1.csv").exists());

    assert!(stdout(&undoc(&["info", book])).contains("1 sheet or slide"));
}

#[test]
fn convert_writes_what_shows_and_json_has_everything() {
    let dir = tempfile::tempdir().unwrap();
    let book = workbook(dir.path());
    let book = book.to_str().unwrap();
    let read = |out: &Path, name: &str| std::fs::read_to_string(out.join(name)).unwrap();

    let shown = dir.path().join("shown");
    let out = undoc(&["convert", book, "--all", "-o", shown.to_str().unwrap()]);
    assert!(reported(&out));
    for name in ["extract.md", "extract.txt"] {
        let written = read(&shown, name);
        assert!(
            written.contains("figures") && !written.contains("secret"),
            "{name}: {written}"
        );
    }
    // Nothing separates the first sheet that shows from the hidden one before it, and one
    // separator stands between the two that show.
    let markdown = read(&shown, "extract.md");
    assert!(markdown.trim_start().starts_with("## Report"), "{markdown}");
    assert_eq!(markdown.matches("\n---\n").count(), 1, "{markdown}");
    assert!(read(&shown, "content.json").contains("secret"));

    let all = dir.path().join("all");
    let out = undoc(&[
        "convert",
        book,
        "--all",
        "--include-hidden",
        "-o",
        all.to_str().unwrap(),
    ]);
    assert!(!reported(&out));
    for name in ["extract.md", "extract.txt"] {
        assert!(read(&all, name).contains("secret"), "{name}");
    }

    let quiet = dir.path().join("quiet");
    let out = undoc(&["convert", book, "-q", "-o", quiet.to_str().unwrap()]);
    assert!(!reported(&out));
}

#[test]
fn convert_respects_no_comments_in_text_output() {
    let dir = tempfile::tempdir().unwrap();
    let book = workbook(dir.path());
    let book = book.to_str().unwrap();

    for no_comments in [false, true] {
        let out = dir.path().join(if no_comments {
            "no-comments"
        } else {
            "comments"
        });
        let mut args = vec!["convert", book, "--all", "-o", out.to_str().unwrap()];
        if no_comments {
            args.push("--no-comments");
        }
        undoc(&args);
        for name in ["extract.txt", "extract.md"] {
            let rendered = std::fs::read_to_string(out.join(name)).unwrap();
            assert!(rendered.contains("figures"), "{name}: {rendered}");
            assert_eq!(
                rendered.contains("TEST COMMENT"),
                !no_comments,
                "{name}: {rendered}"
            );
        }
    }
}

/// The commands write a workbook sheet by sheet; what comes out is the text the library gives.
#[test]
fn convert_writes_the_text_of_the_library() {
    let dir = tempfile::tempdir().unwrap();
    let book = workbook(dir.path());
    let doc = undoc::parse_file(&book).unwrap();
    for (hidden, comments) in [(false, true), (true, true), (true, false)] {
        let out = dir.path().join(format!("{hidden}-{comments}"));
        let mut args = vec![
            "convert",
            book.to_str().unwrap(),
            "--formats",
            "txt",
            "-o",
            out.to_str().unwrap(),
        ];
        args.extend(hidden.then_some("--include-hidden"));
        args.extend((!comments).then_some("--no-comments"));
        undoc(&args);
        let options = undoc::render::RenderOptions::default()
            .with_include_hidden(hidden)
            .with_include_comments(comments);
        assert_eq!(
            std::fs::read_to_string(out.join("extract.txt")).unwrap(),
            undoc::render::to_text(&doc, &options).unwrap()
        );
    }
}
