//! End-to-end tests over BIFF8 workbooks the tests assemble themselves: workbook globals and
//! worksheet substreams in a `Workbook` stream, in a CFB container.

use super::XlsParser;
use crate::error::Error;
use crate::model::{Block, RowVisibility};
use crate::officeart::tests::{fbse, fopt, png_blip};

pub(super) fn rec(out: &mut Vec<u8>, kind: u16, data: &[u8]) {
    out.extend_from_slice(&kind.to_le_bytes());
    out.extend_from_slice(&(data.len() as u16).to_le_bytes());
    out.extend_from_slice(data);
}

fn bof(kind: u16) -> Vec<u8> {
    let mut d = vec![0u8; 16];
    d[0..2].copy_from_slice(&0x0600u16.to_le_bytes());
    d[2..4].copy_from_slice(&kind.to_le_bytes());
    d
}

/// `XLUnicodeString`, compressed when every character fits in a byte.
fn xl_string(s: &str) -> Vec<u8> {
    let units: Vec<u16> = s.encode_utf16().collect();
    let mut d = (units.len() as u16).to_le_bytes().to_vec();
    if units.iter().all(|&u| u < 0x100) {
        d.push(0);
        d.extend(units.iter().map(|&u| u as u8));
    } else {
        d.push(1);
        d.extend(units.iter().flat_map(|u| u.to_le_bytes()));
    }
    d
}

fn cell_head(row: u16, col: u16, xf: u16) -> Vec<u8> {
    [row, col, xf]
        .iter()
        .flat_map(|v| v.to_le_bytes())
        .collect()
}

/// A cell record of a worksheet.
enum C {
    Sst(u16, u16, u32),
    Number(u16, u16, u16, f64),
    Rk(u16, u16, u16, u32),
    MulRk(u16, u16, Vec<(u16, u32)>),
    FormulaString(u16, u16, &'static str),
    Bool(u16, u16, bool),
    Error(u16, u16, u8),
    Merge(u16, u16, u16, u16),
    Link(u16, u16, &'static str),
    Comment(u16, u16, u16, &'static str),
    /// A cell with rich text runs (`RSTRING`).
    Rich(u16, u16, &'static str),
    /// A chart embedded in the sheet: a substream of its own, BOF to EOF.
    EmbeddedChart,
    /// A `ROW` record: the row, and the byte its `fDyZero` is in.
    Row(u16, u8),
    /// A `COLINFO` record: the first and last column, and its flags.
    Columns(u16, u16, u8),
    /// The sheet has a filter in force.
    FilterMode,
    /// A `WINDOW2` record, by its flags.
    Window(u16),
}

struct Sheet {
    name: &'static str,
    /// BOUNDSHEET8 `dt`: 0 worksheet, 2 chart.
    kind: u8,
    cells: Vec<C>,
}

/// The pictures of a workbook: the blip store (a PNG kept in an entry, or an emptied slot), and
/// for each sheet the shapes its drawing has — `(picture index, alternative text)`.
struct Pictures {
    store: Vec<Option<&'static [u8]>>,
    drawings: Vec<Vec<(u32, Option<&'static str>)>>,
    /// Write the drawing group as two consecutive `MsoDrawingGroup` records, and each drawing
    /// spread over the records Excel spreads it over: an `MsoDrawing`, the continuation after an
    /// `Obj`, a text box's `TXO` with its own text and formatting and then more of the drawing,
    /// and a last `MsoDrawing`.
    spread: bool,
}

fn art(version: u8, instance: u16, kind: u16, data: &[u8]) -> Vec<u8> {
    let mut out = ((instance << 4) | version as u16).to_le_bytes().to_vec();
    out.extend(kind.to_le_bytes());
    out.extend((data.len() as u32).to_le_bytes());
    out.extend(data);
    out
}

/// A sheet's drawing: a group shape of its own, then one picture shape per `(pib, alt)`.
fn escher_drawing(shapes: &[(u32, Option<&'static str>)]) -> Vec<u8> {
    let fsp = |kind: u16, id: u32| {
        let mut d = id.to_le_bytes().to_vec();
        d.extend([0u8; 4]);
        art(2, kind, 0xF00A, &d)
    };
    let mut parts = vec![art(0xF, 0, 0xF004, &fsp(0, 1024))];
    for (i, (pib, alt)) in shapes.iter().enumerate() {
        parts.push(art(
            0xF,
            0,
            0xF004,
            &[fsp(75, 1025 + i as u32), fopt(Some(*pib), *alt)].concat(),
        ));
    }
    art(
        0xF,
        0,
        0xF002,
        &[
            art(0, 1, 0xF008, &[0u8; 8]),
            art(0xF, 0, 0xF003, &parts.concat()),
        ]
        .concat(),
    )
}

#[derive(Default)]
struct Book {
    pictures: Option<Pictures>,
    sheets: Vec<Sheet>,
    strings: Vec<&'static str>,
    /// Split the shared string table into a CONTINUE after this many bytes of its data.
    split_sst_at: Option<usize>,
    encrypted: bool,
    biff_version: Option<u16>,
    /// `hsState` of the sheets, in order; 0 past its end.
    states: Vec<u8>,
    /// The ranges the sheets' filters cover: `(sheet counted from 1, first row, last row)`.
    filters: Vec<(u16, u16, u16)>,
}

fn build(book: Book) -> Vec<u8> {
    let mut globals = Vec::new();
    let mut first = bof(0x0005);
    if let Some(v) = book.biff_version {
        first[0..2].copy_from_slice(&v.to_le_bytes());
    }
    rec(&mut globals, 0x0809, &first);
    if book.encrypted {
        rec(&mut globals, 0x002F, &[0, 0]);
    }
    let mut format = 164u16.to_le_bytes().to_vec();
    format.extend(xl_string("yyyy\\-mm\\-dd"));
    rec(&mut globals, 0x041E, &format);
    // XF 0 general, XF 1 built-in date (14), XF 2 the custom date format.
    for ifmt in [0u16, 14, 164] {
        let mut xf = vec![0u8; 20];
        xf[2..4].copy_from_slice(&ifmt.to_le_bytes());
        rec(&mut globals, 0x00E0, &xf);
    }
    let mut patch_at = Vec::new();
    for (i, sheet) in book.sheets.iter().enumerate() {
        let mut d = vec![0u8; 4];
        d.push(book.states.get(i).copied().unwrap_or(0));
        d.push(sheet.kind);
        let name: Vec<u16> = sheet.name.encode_utf16().collect();
        d.push(name.len() as u8);
        d.push(0);
        d.extend(name.iter().map(|&u| u as u8));
        patch_at.push(globals.len() + 4);
        rec(&mut globals, 0x0085, &d);
    }
    for (sheet, first, last) in &book.filters {
        let mut d = vec![0x20, 0, 0, 1, 11, 0, 0, 0]; // built in; one character; 11 bytes of formula
        d.extend(sheet.to_le_bytes());
        d.extend([0, 0, 0, 0, 0, 0x0D, 0x3B, 0, 0]);
        d.extend([*first, *last, 0, 1].iter().flat_map(|v| v.to_le_bytes()));
        rec(&mut globals, 0x0018, &d);
    }
    let mut sst = Vec::new();
    sst.extend((book.strings.len() as u32).to_le_bytes());
    sst.extend((book.strings.len() as u32).to_le_bytes());
    for s in &book.strings {
        sst.extend(xl_string(s));
    }
    match book.split_sst_at {
        Some(at) => {
            rec(&mut globals, 0x00FC, &sst[..at]);
            // A string split mid-characters restarts with its flags byte.
            rec(&mut globals, 0x003C, &[&[0x01][..], &sst[at..]].concat());
        }
        None => rec(&mut globals, 0x00FC, &sst),
    }
    if let Some(pictures) = &book.pictures {
        let entries: Vec<u8> = pictures
            .store
            .iter()
            .flat_map(|entry| match entry {
                Some(png) => {
                    let blip = png_blip(png);
                    fbse(blip.len() as u32, 0, &blip)
                }
                None => fbse(0, 0, &[]),
            })
            .collect();
        let group = art(
            0xF,
            0,
            0xF000,
            &art(0xF, pictures.store.len() as u16, 0xF001, &entries),
        );
        if pictures.spread {
            let cut = group.len() / 3;
            rec(&mut globals, 0x00EB, &group[..cut]);
            rec(&mut globals, 0x00EB, &group[cut..]);
        } else {
            rec(&mut globals, 0x00EB, &group);
        }
    }
    rec(&mut globals, 0x000A, &[]);

    let mut stream = globals;
    for (i, sheet) in book.sheets.iter().enumerate() {
        let offset = stream.len() as u32;
        stream[patch_at[i]..patch_at[i] + 4].copy_from_slice(&offset.to_le_bytes());
        rec(&mut stream, 0x0809, &bof(0x0010));
        let mut merges = Vec::new();
        let mut notes = Vec::new();
        for c in &sheet.cells {
            match c {
                C::Sst(r, col, i) => {
                    let mut d = cell_head(*r, *col, 0);
                    d.extend(i.to_le_bytes());
                    rec(&mut stream, 0x00FD, &d);
                }
                C::Number(r, col, xf, v) => {
                    let mut d = cell_head(*r, *col, *xf);
                    d.extend(v.to_le_bytes());
                    rec(&mut stream, 0x0203, &d);
                }
                C::Rk(r, col, xf, rk) => {
                    let mut d = cell_head(*r, *col, *xf);
                    d.extend(rk.to_le_bytes());
                    rec(&mut stream, 0x027E, &d);
                }
                C::MulRk(r, first, values) => {
                    let mut d: Vec<u8> =
                        [*r, *first].iter().flat_map(|v| v.to_le_bytes()).collect();
                    for (xf, rk) in values {
                        d.extend(xf.to_le_bytes());
                        d.extend(rk.to_le_bytes());
                    }
                    d.extend((first + values.len() as u16 - 1).to_le_bytes());
                    rec(&mut stream, 0x00BD, &d);
                }
                C::FormulaString(r, col, text) => {
                    let mut d = cell_head(*r, *col, 0);
                    d.extend([0, 0, 0, 0, 0, 0, 0xFF, 0xFF]);
                    d.extend([0u8; 6]);
                    rec(&mut stream, 0x0006, &d);
                    rec(&mut stream, 0x0207, &xl_string(text));
                }
                C::Bool(r, col, v) => {
                    let mut d = cell_head(*r, *col, 0);
                    d.extend([*v as u8, 0]);
                    rec(&mut stream, 0x0205, &d);
                }
                C::Error(r, col, code) => {
                    let mut d = cell_head(*r, *col, 0);
                    d.extend([*code, 1]);
                    rec(&mut stream, 0x0205, &d);
                }
                C::Rich(r, col, text) => {
                    let mut d = cell_head(*r, *col, 0);
                    d.extend(xl_string(text));
                    d.extend(1u16.to_le_bytes()); // one formatting run
                    d.extend([0u8; 4]);
                    rec(&mut stream, 0x00D6, &d);
                }
                C::EmbeddedChart => {
                    rec(&mut stream, 0x0809, &bof(0x0020));
                    rec(&mut stream, 0x1002, &[0u8; 16]); // CHART
                    rec(&mut stream, 0x000A, &[]);
                }
                C::Row(row, flags) => {
                    let mut d = row.to_le_bytes().to_vec();
                    d.extend([0, 0, 1, 0, 0xFF, 0, 0, 0, 0, 0, *flags, 1, 0x0F, 0]);
                    rec(&mut stream, 0x0208, &d);
                }
                C::Columns(first, last, flags) => {
                    let mut d: Vec<u8> = [*first, *last, 0x0900, 0x0F]
                        .iter()
                        .flat_map(|v| v.to_le_bytes())
                        .collect();
                    d.extend([*flags, 0, 0, 0]);
                    rec(&mut stream, 0x007D, &d);
                }
                C::Window(flags) => {
                    let d = [&flags.to_le_bytes()[..], &[0u8; 16]].concat();
                    rec(&mut stream, 0x023E, &d);
                }
                C::FilterMode => rec(&mut stream, 0x009B, &[]),
                C::Merge(top, bottom, left, right) => merges.push([*top, *bottom, *left, *right]),
                C::Link(r, col, url) => {
                    let mut d: Vec<u8> = [*r, *r, *col, *col]
                        .iter()
                        .flat_map(|v| v.to_le_bytes())
                        .collect();
                    d.extend([0u8; 16]); // hlinkClsid
                    d.extend(2u32.to_le_bytes());
                    d.extend(0x03u32.to_le_bytes()); // has moniker, absolute
                    d.extend([
                        0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA,
                        0x00, 0x4B, 0xA9, 0x0B,
                    ]);
                    let units: Vec<u16> = url.encode_utf16().chain([0]).collect();
                    d.extend(((units.len() * 2) as u32).to_le_bytes());
                    d.extend(units.iter().flat_map(|u| u.to_le_bytes()));
                    rec(&mut stream, 0x01B8, &d);
                }
                C::Comment(r, col, id, text) => {
                    let mut obj: Vec<u8> = [0x15u16, 0x12, 0x19, *id]
                        .iter()
                        .flat_map(|v| v.to_le_bytes())
                        .collect();
                    obj.extend([0u8; 14 + 4]);
                    rec(&mut stream, 0x005D, &obj);
                    let mut txo = vec![0u8; 18];
                    txo[10..12].copy_from_slice(&(text.len() as u16).to_le_bytes());
                    rec(&mut stream, 0x01B6, &txo);
                    let mut chars = vec![0u8];
                    chars.extend(text.bytes());
                    rec(&mut stream, 0x003C, &chars);
                    rec(&mut stream, 0x003C, &[0u8; 16]);
                    notes.push((*r, *col, *id));
                }
            }
        }
        for (r, col, id) in &notes {
            let mut d: Vec<u8> = [*r, *col, 0, *id]
                .iter()
                .flat_map(|v| v.to_le_bytes())
                .collect();
            d.extend(xl_string("A. Author"));
            rec(&mut stream, 0x001C, &d);
        }
        if let Some(pictures) = &book.pictures {
            let shapes = pictures.drawings.get(i).map(Vec::as_slice).unwrap_or(&[]);
            if !shapes.is_empty() {
                let whole = escher_drawing(shapes);
                if pictures.spread {
                    let q = whole.len() / 4;
                    rec(&mut stream, 0x00EC, &whole[..q]);
                    rec(&mut stream, 0x005D, &[0u8; 26]);
                    rec(&mut stream, 0x003C, &whole[q..2 * q]);
                    // A text box: 3 characters, 8 bytes of formatting runs — then the drawing again.
                    let mut txo = vec![0u8; 18];
                    txo[10..12].copy_from_slice(&3u16.to_le_bytes());
                    txo[12..14].copy_from_slice(&8u16.to_le_bytes());
                    rec(&mut stream, 0x01B6, &txo);
                    rec(&mut stream, 0x003C, b"\0abc");
                    rec(&mut stream, 0x003C, &[0u8; 8]);
                    rec(&mut stream, 0x003C, &whole[2 * q..3 * q]);
                    rec(&mut stream, 0x00EC, &whole[3 * q..]);
                } else {
                    rec(&mut stream, 0x00EC, &whole);
                }
            }
        }
        if !merges.is_empty() {
            let mut d = (merges.len() as u16).to_le_bytes().to_vec();
            for m in &merges {
                d.extend(m.iter().flat_map(|v| v.to_le_bytes()));
            }
            rec(&mut stream, 0x00E5, &d);
        }
        rec(&mut stream, 0x000A, &[]);
    }

    let mut container = cfb::CompoundFile::create(std::io::Cursor::new(Vec::new())).unwrap();
    let mut s = container.create_stream("/Workbook").unwrap();
    std::io::Write::write_all(&mut s, &stream).unwrap();
    drop(s);
    container.flush().unwrap();
    container.into_inner().into_inner()
}

fn parse(book: Book) -> crate::Result<crate::Document> {
    XlsParser::from_bytes(build(book))?.parse()
}

pub(super) fn grid(doc: &crate::Document, sheet: usize) -> Vec<Vec<String>> {
    let Some(Block::Table(table)) = doc.sections[sheet].content.first() else {
        panic!(
            "sheet {sheet} has no table: {:?}",
            doc.sections[sheet].content
        );
    };
    table
        .rows
        .iter()
        .map(|r| r.cells.iter().map(|c| c.plain_text()).collect())
        .collect()
}

fn rk_int(n: i32) -> u32 {
    ((n << 2) as u32) | 0x02
}

#[test]
fn cells_of_every_kind_land_in_their_grid_positions() {
    let doc = parse(Book {
        strings: vec!["Item", "Qty", "Bolt"],
        sheets: vec![Sheet {
            name: "Stock",
            kind: 0,
            cells: vec![
                C::Sst(0, 0, 0),
                C::Sst(0, 1, 1),
                C::Sst(1, 0, 2),
                C::Rk(1, 1, 0, rk_int(12)),
                C::MulRk(2, 1, vec![(0, rk_int(3)), (0, (125 << 2) | 0x03)]),
                C::FormulaString(3, 0, "computed"),
                C::Bool(3, 1, true),
                C::Error(3, 2, 0x07),
                C::Number(4, 0, 0, 0.1),
            ],
        }],
        ..Default::default()
    })
    .unwrap();
    assert_eq!(doc.format, crate::FormatType::Xls);
    assert_eq!(doc.sections[0].name.as_deref(), Some("Stock"));
    assert_eq!(
        grid(&doc, 0),
        [
            vec!["Item", "Qty"],
            vec!["Bolt", "12"],
            vec!["", "3", "1.25"],
            vec!["computed", "TRUE", "#DIV/0!"],
            vec!["0.1"],
        ]
    );
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!()
    };
    assert!(table.rows[0].is_header && !table.rows[1].is_header);
}

#[test]
fn date_formatted_numbers_read_as_dates() {
    let doc = parse(Book {
        sheets: vec![Sheet {
            name: "Dates",
            kind: 0,
            cells: vec![
                C::Number(0, 0, 1, 45292.0),
                C::Rk(0, 1, 2, rk_int(45293)),
                C::Number(0, 2, 0, 45292.0),
            ],
        }],
        ..Default::default()
    })
    .unwrap();
    assert_eq!(grid(&doc, 0), [["2024-01-01", "2024-01-02", "45292"]]);
}

#[test]
fn merged_cells_span_and_cover() {
    let doc = parse(Book {
        strings: vec!["Wide", "Tall", "x"],
        sheets: vec![Sheet {
            name: "M",
            kind: 0,
            cells: vec![
                C::Sst(0, 0, 0),
                C::Sst(1, 0, 1),
                C::Sst(1, 1, 2),
                C::Sst(2, 1, 2),
                C::Merge(0, 0, 0, 1),
                C::Merge(1, 2, 0, 0),
            ],
        }],
        ..Default::default()
    })
    .unwrap();
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!()
    };
    assert_eq!(table.rows[0].cells[0].col_span, 2);
    assert_eq!(table.rows[1].cells[0].row_span, 2);
    assert_eq!(
        table.rows[2].cells.len(),
        1,
        "the covered position has no cell"
    );
}

#[test]
fn a_shared_string_split_across_continue_records_reads_whole() {
    // "Grüße 한국" is stored as UTF-16 (it has a character above U+00FF); split it mid-string.
    let doc = parse(Book {
        strings: vec!["first", "Grüße 한국"],
        split_sst_at: Some(8 + 3 + 5 + 3 + 6),
        sheets: vec![Sheet {
            name: "S",
            kind: 0,
            cells: vec![C::Sst(0, 0, 0), C::Sst(0, 1, 1)],
        }],
        ..Default::default()
    })
    .unwrap();
    assert_eq!(grid(&doc, 0), [["first", "Grüße 한국"]]);
}

#[test]
fn chart_sheets_are_not_sections() {
    let doc = parse(Book {
        strings: vec!["v"],
        sheets: vec![
            Sheet {
                name: "Chart1",
                kind: 2,
                cells: vec![],
            },
            Sheet {
                name: "Data",
                kind: 0,
                cells: vec![C::Sst(0, 0, 0)],
            },
        ],
        ..Default::default()
    })
    .unwrap();
    assert_eq!(doc.sections.len(), 1);
    assert_eq!(doc.sections[0].name.as_deref(), Some("Data"));
}

#[test]
fn an_encrypted_workbook_is_reported_as_encrypted() {
    let err = parse(Book {
        encrypted: true,
        ..Default::default()
    })
    .unwrap_err();
    assert!(matches!(err, Error::Encrypted), "{err}");
}

#[test]
fn an_unknown_biff_version_is_named_as_unsupported() {
    let err = parse(Book {
        biff_version: Some(0x0400),
        ..Default::default()
    })
    .unwrap_err();
    assert!(
        matches!(err, Error::UnsupportedFormat(ref m) if m.contains("0x0400")),
        "{err}"
    );
}

/// An embedded chart is a substream inside the worksheet's, with an EOF of its own; the
/// sheet goes on after it — merges and comments are written at the sheet's end.
#[test]
fn an_embedded_chart_does_not_end_its_sheet() {
    let doc = parse(Book {
        strings: vec!["Wide", "after"],
        sheets: vec![Sheet {
            name: "S",
            kind: 0,
            cells: vec![
                C::Sst(0, 0, 0),
                C::EmbeddedChart,
                C::Sst(1, 0, 1),
                C::Comment(1, 0, 3, "kept"),
                C::Merge(0, 0, 0, 1),
            ],
        }],
        ..Default::default()
    })
    .unwrap();
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!()
    };
    assert_eq!(table.rows[0].cells[0].col_span, 2);
    assert_eq!(
        table.rows[1].cells[0].text_with_comment(),
        "after [Comment: kept]"
    );
}

#[test]
fn a_rich_text_cell_reads_as_its_text() {
    let doc = parse(Book {
        sheets: vec![Sheet {
            name: "S",
            kind: 0,
            cells: vec![C::Rich(0, 0, "bold start, plain rest")],
        }],
        ..Default::default()
    })
    .unwrap();
    assert_eq!(grid(&doc, 0), [["bold start, plain rest"]]);
}

#[test]
fn the_library_entry_points_read_an_xls() {
    let bytes = build(Book {
        strings: vec!["Name", "Ada"],
        sheets: vec![Sheet {
            name: "People",
            kind: 0,
            cells: vec![C::Sst(0, 0, 0), C::Sst(1, 0, 1)],
        }],
        ..Default::default()
    });
    let doc = crate::parse_bytes(&bytes).unwrap();
    let markdown =
        crate::render::to_markdown(&doc, &crate::render::RenderOptions::default()).unwrap();
    assert!(markdown.contains("| Name |"), "{markdown}");
    assert!(markdown.contains("| Ada |"), "{markdown}");
}

#[test]
fn hyperlinks_and_comments_attach_to_their_cells() {
    let doc = parse(Book {
        strings: vec!["Site", "Note me"],
        sheets: vec![Sheet {
            name: "S",
            kind: 0,
            cells: vec![
                C::Sst(0, 0, 0),
                C::Sst(0, 1, 1),
                C::Link(0, 0, "https://example.com/"),
                C::Comment(0, 1, 7, "A. Author:\ncheck this"),
                C::Comment(4, 0, 8, "on an empty cell"),
            ],
        }],
        ..Default::default()
    })
    .unwrap();
    let Some(Block::Table(table)) = doc.sections[0].content.first() else {
        panic!()
    };
    let cells = |r: usize| &table.rows[r].cells;
    assert_eq!(
        cells(0)[0].content[0].runs[0].hyperlink.as_deref(),
        Some("https://example.com/")
    );
    assert_eq!(cells(0)[1].plain_text(), "Note me");
    assert_eq!(
        cells(0)[1].comment.as_deref(),
        Some("A. Author:\ncheck this")
    );
    assert_eq!(cells(1)[0].comment.as_deref(), Some("on an empty cell"));
    let numbers: Vec<_> = table.rows.iter().map(|r| r.sheet_row).collect();
    assert_eq!(numbers, [Some(1), Some(5)]);
}

const PNG_A: &[u8] = b"\x89PNG\r\n\x1a\nfirst";
const PNG_B: &[u8] = b"\x89PNG\r\n\x1a\nsecond";

fn sheet(name: &'static str) -> Sheet {
    Sheet {
        name,
        kind: 0,
        cells: vec![C::Sst(0, 0, 0)],
    }
}

/// The image blocks of a sheet: (resource id, alt text).
fn sheet_images(doc: &crate::Document, sheet: usize) -> Vec<(String, Option<String>)> {
    doc.sections[sheet]
        .content
        .iter()
        .filter_map(|b| match b {
            Block::Image {
                resource_id,
                alt_text,
                ..
            } => Some((resource_id.clone(), alt_text.clone())),
            _ => None,
        })
        .collect()
}

#[test]
fn a_picture_shape_is_an_image_after_the_table_of_its_sheet() {
    let doc = parse(Book {
        strings: vec!["Logo"],
        sheets: vec![sheet("Report")],
        pictures: Some(Pictures {
            store: vec![Some(PNG_A), Some(PNG_B)],
            drawings: vec![vec![(2, Some("Company logo")), (1, None)]],
            spread: false,
        }),
        ..Default::default()
    })
    .unwrap();
    assert!(matches!(doc.sections[0].content[0], Block::Table(_)));
    let images = sheet_images(&doc, 0);
    assert_eq!(images.len(), 2);
    // Picture index 2 is the second entry of the store.
    assert_eq!(images[0].1.as_deref(), Some("Company logo"));
    assert_eq!(doc.resources[&images[0].0].data, PNG_B);
    assert_eq!(doc.resources[&images[1].0].data, PNG_A);
    assert_eq!(
        doc.resources[&images[0].0].filename.as_deref(),
        Some("image1.png")
    );
}

#[test]
fn a_drawing_spread_over_obj_and_text_box_continuations_is_read_whole() {
    // The drawing group in two consecutive records; the drawing in an `MsoDrawing`, the
    // continuation after an `Obj`, a text box's own text and formatting and what follows it, and
    // a last `MsoDrawing`: the third and fourth pictures are in the bytes that follow the text.
    let doc = parse(Book {
        strings: vec!["x"],
        sheets: vec![sheet("S")],
        pictures: Some(Pictures {
            store: vec![Some(PNG_A), Some(PNG_B)],
            drawings: vec![vec![
                (1, Some("one")),
                (2, Some("two")),
                (1, Some("three")),
                (2, Some("four")),
            ]],
            spread: true,
        }),
        ..Default::default()
    })
    .unwrap();
    let alts: Vec<Option<String>> = sheet_images(&doc, 0).into_iter().map(|i| i.1).collect();
    let want: Vec<Option<String>> = ["one", "two", "three", "four"]
        .iter()
        .map(|s| Some(s.to_string()))
        .collect();
    assert_eq!(alts, want);
}

#[test]
fn a_picture_drawn_on_two_sheets_is_one_resource() {
    let doc = parse(Book {
        strings: vec!["x"],
        sheets: vec![sheet("One"), sheet("Two")],
        pictures: Some(Pictures {
            store: vec![Some(PNG_A)],
            drawings: vec![vec![(1, None)], vec![(1, Some("again"))]],
            spread: false,
        }),
        ..Default::default()
    })
    .unwrap();
    assert_eq!(doc.resources.len(), 1);
    assert_eq!(sheet_images(&doc, 0)[0].0, sheet_images(&doc, 1)[0].0);
    assert_eq!(sheet_images(&doc, 1)[0].1.as_deref(), Some("again"));
}

#[test]
fn an_emptied_slot_and_a_missing_entry_show_no_picture() {
    let doc = parse(Book {
        strings: vec!["x"],
        sheets: vec![sheet("S")],
        pictures: Some(Pictures {
            store: vec![None, Some(PNG_A)],
            // Index 1 is an emptied slot, 5 is past the store, 0 names nothing.
            drawings: vec![vec![(1, None), (5, None), (0, None), (2, Some("kept"))]],
            spread: false,
        }),
        ..Default::default()
    })
    .unwrap();
    assert_eq!(grid(&doc, 0), [vec!["x"]]);
    assert_eq!(sheet_images(&doc, 0).len(), 1);
    assert_eq!(doc.resources.len(), 1);
}

#[test]
fn a_workbook_without_a_drawing_is_read_as_before() {
    let doc = parse(Book {
        strings: vec!["x"],
        sheets: vec![sheet("S")],
        ..Default::default()
    })
    .unwrap();
    assert!(sheet_images(&doc, 0).is_empty());
    assert!(doc.resources.is_empty());
}

#[test]
fn the_same_workbook_gives_the_same_output_every_time() {
    let png: &'static [&'static [u8]] = &[
        PNG_A,
        PNG_B,
        b"\x89PNG\r\n\x1a\nthird",
        b"\x89PNG\r\n\x1a\nfourth",
    ];
    crate::assert_deterministic("xls", || {
        parse(Book {
            strings: vec!["x"],
            sheets: vec![sheet("One"), sheet("Two")],
            pictures: Some(Pictures {
                store: png.iter().map(|p| Some(*p)).collect(),
                drawings: vec![
                    vec![(4, None), (1, Some("a")), (3, None)],
                    vec![(2, None), (4, Some("b"))],
                ],
                spread: true,
            }),
            ..Default::default()
        })
        .unwrap()
    });
}

#[test]
fn hidden_sheets_are_marked() {
    use crate::model::Visibility;
    let doc = parse(Book {
        sheets: vec![sheet("Shown"), sheet("Hidden"), sheet("Very")],
        // The bits above the state are unused, and not part of it.
        states: vec![0xFC, 1, 2],
        strings: vec!["cell"],
        ..Default::default()
    })
    .unwrap();
    let states: Vec<Visibility> = doc.sections.iter().map(|s| s.visibility).collect();
    assert_eq!(
        states,
        [
            Visibility::Visible,
            Visibility::Hidden,
            Visibility::VeryHidden
        ]
    );
}

/// The table of a sheet, and each of its rows' number and visibility.
fn row_states(
    doc: &crate::Document,
    sheet: usize,
) -> (&crate::model::Table, Vec<(u32, RowVisibility)>) {
    let Some(Block::Table(table)) = doc.sections[sheet].content.first() else {
        panic!("no table")
    };
    let rows = table.rows.iter();
    let rows = rows.map(|r| (r.sheet_row.unwrap(), r.visibility)).collect();
    (table, rows)
}

/// The window's `fDspZeros` bit is clear where the sheet shows its zeros as empty cells.
#[test]
fn a_zero_in_a_sheet_that_shows_none_is_marked_as_not_shown() {
    for (flags, shown) in [(0x06B6, None), (0x06A6, Some(""))] {
        let doc = parse(Book {
            strings: vec!["a"],
            sheets: vec![Sheet {
                name: "S",
                kind: 0,
                cells: vec![
                    C::Sst(0, 0, 0),
                    C::Number(0, 1, 0, 0.0),
                    C::Number(0, 2, 0, 7.0),
                    C::Window(flags),
                ],
            }],
            ..Default::default()
        })
        .unwrap();
        let (table, _) = row_states(&doc, 0);
        let cells = &table.rows[0].cells;
        assert_eq!(cells[1].plain_text(), "0");
        let displayed: Vec<_> = cells.iter().map(|c| c.displayed.as_deref()).collect();
        assert_eq!(displayed, [None, shown, None]);
    }
}

#[test]
fn hidden_rows_and_columns_are_marked_and_kept() {
    let doc = parse(Book {
        strings: vec!["a", "b", "c"],
        sheets: vec![Sheet {
            name: "S",
            kind: 0,
            cells: vec![
                C::Columns(1, 1, 1),
                C::Columns(2, 2, 0),
                C::Columns(3, 255, 1),
                C::Row(0, 0),
                // Folded away in an outline, and only folded: the collapsed flag is another bit.
                C::Row(1, 0x21),
                C::Row(2, 0x10),
                C::Sst(0, 0, 0),
                C::Sst(0, 2, 2),
                C::Sst(1, 1, 1),
                C::Sst(2, 0, 0),
                C::Row(4, 0x20),
                C::Comment(4, 0, 8, "on an empty cell"),
            ],
        }],
        ..Default::default()
    })
    .unwrap();
    let (table, rows) = row_states(&doc, 0);
    use RowVisibility::{Hidden, Visible};
    assert_eq!(rows, [(1, Visible), (2, Hidden), (3, Visible), (5, Hidden)]);
    assert_eq!(table.rows[1].cells[1].plain_text(), "b");
    // Columns past the table's last are none of its.
    assert_eq!(table.hidden_columns, [2]);
    let hidden = doc.hidden_content();
    assert_eq!(
        (hidden.rows, hidden.filtered_rows, hidden.columns),
        (2, 0, 1)
    );
    // Written, so not among what is left out.
    assert!(doc.omissions().is_empty());
}

#[test]
fn a_filter_in_force_tells_its_rows_from_hidden_ones() {
    let cells = |filtered: bool| {
        let mut cells = vec![C::Row(1, 0x20), C::Row(3, 0x20)];
        cells.extend((0..4).map(|row| C::Sst(row, 0, 0)));
        cells.extend(filtered.then_some(C::FilterMode));
        cells
    };
    let sheet = |name, kind, filtered| Sheet {
        name,
        kind,
        cells: cells(filtered),
    };
    let doc = parse(Book {
        strings: vec!["a"],
        // Names count the chart sheet, which has no table.
        sheets: vec![
            sheet("Chart", 2, false),
            sheet("On", 0, true),
            sheet("Off", 0, false),
        ],
        filters: vec![(2, 0, 2), (3, 0, 2)],
        ..Default::default()
    })
    .unwrap();
    use RowVisibility::{Filtered, Hidden, Visible};
    let states = |sheet| {
        row_states(&doc, sheet)
            .1
            .into_iter()
            .map(|r| r.1)
            .collect::<Vec<_>>()
    };
    // The last row is below the filter's range.
    assert_eq!(states(0), [Visible, Filtered, Visible, Hidden]);
    assert_eq!(states(1), [Visible, Hidden, Visible, Hidden]);
}
