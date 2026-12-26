//! Assembles the main document text of a Word 97-2003 file into the document model.

use std::collections::HashMap;
use std::io::Read;

use super::chars::{self, CharProps, ChpxIndex};
use super::fib;
use super::fib::FcLcb;
use super::fonts;
use super::lists::{self, ListCounter, ListTable};
use super::props::{self, PapxIndex, ParaProps, StyleInfo, VertMerge};
use super::shapes::{self, Drawing};
use super::text::{self, DocChar};
use super::word6;
use crate::detect::FormatType;
use crate::error::{Error, Result};
use crate::model::{
    Block, Cell, Comment, Document, HeadingLevel, InlineImage, ListInfo, ListType, Paragraph,
    Resource, RevisionType, Row, Section, Table, TextRun, TextStyle,
};

/// Paragraph mark.
const PARAGRAPH_END: char = '\r';
/// Cell mark, and the row-end mark of a table row.
const CELL_END: char = '\u{07}';
/// Manual line break.
const LINE_BREAK: char = '\u{0B}';
/// Page break or section mark.
const PAGE_BREAK: char = '\u{0C}';
/// Field begin, separator and end.
const FIELD_BEGIN: char = '\u{13}';
const FIELD_SEPARATOR: char = '\u{14}';
const FIELD_END: char = '\u{15}';
/// Picture anchor: an inline picture whose bytes are in the `Data` stream.
const PICTURE: char = '\u{01}';
/// Auto-numbered note reference.
const NOTE_REFERENCE: char = '\u{02}';
/// Comment reference.
const COMMENT_REFERENCE: char = '\u{05}';
/// Anchor of a drawn object: a floating shape, found through the table of anchors.
const DRAWN_OBJECT: char = '\u{08}';
/// Non-breaking and optional hyphens.
const NON_BREAKING_HYPHEN: char = '\u{1E}';
const OPTIONAL_HYPHEN: char = '\u{1F}';

/// Reader for Word 97-2003 binary documents (.doc).
pub struct DocParser {
    data: Vec<u8>,
}

impl DocParser {
    /// Open a .doc file.
    #[cfg(not(target_arch = "wasm32"))]
    pub fn open(path: impl AsRef<std::path::Path>) -> Result<Self> {
        let path = path.as_ref();
        Ok(Self {
            data: std::fs::read(path).map_err(|e| Error::read_file(path, e))?,
        })
    }

    /// Read a .doc document held in memory.
    pub fn from_bytes(data: Vec<u8>) -> Result<Self> {
        Ok(Self { data })
    }

    /// Parse the document.
    pub fn parse(&mut self) -> Result<Document> {
        let mut container = crate::cfb_open::open(&self.data)
            .map_err(|e| Error::InvalidData(format!("Word document: unreadable container: {e}")))?;
        let word_document = read_stream(&mut container, "/WordDocument")?;
        match fib::parse(&word_document)? {
            fib::Format::Word97(fib) => Self::parse_word97(container, word_document, fib),
            fib::Format::Word6(fib) => Self::parse_word6(container, word_document, fib),
        }
    }

    /// A Word 6.0 or Word 95 document: its text -- paragraphs, breaks, field results -- in
    /// the document's code page, with the paragraph properties that make structure (tables,
    /// heading styles) and the character formatting Markdown carries. Its notes, headers and
    /// pictures are not read.
    fn parse_word6(
        mut container: crate::cfb_open::Container<'_>,
        word_document: Vec<u8>,
        fib: fib::Word6Fib,
    ) -> Result<Document> {
        let codepage = word6::code_page(&word_document, fib.sttbf_ffn);
        let pieces = match fib.clx {
            Some(clx) => word6::pieces(&word_document, clx)?,
            None => vec![text::Piece {
                cp_start: 0,
                cp_end: fib.ccp_text,
                fc: fib.fc_min,
                compressed: true,
            }],
        };
        let chars = word6::read_chars(&word_document, &pieces, fib.ccp_text, codepage)?;

        let mut doc = Document::new();
        doc.format = FormatType::Doc;
        doc.metadata = crate::summary::read(&mut container);
        let mut section = Section::new(0);
        let papx = word6::read_papx(&word_document, fib.plcf_bte_papx);
        let styles = word6::read_styles(&word_document, fib.stshf, codepage);
        let chpx = word6::read_chpx(&word_document, fib.plcf_bte_chpx);
        let lists = ListTable::default();
        let mut assembler = Assembler::new(&papx, &chpx, &styles, &[], &lists, &[], &[]);
        for block in assembler.run(&chars) {
            section.add_block(block);
        }
        doc.add_section(section);
        Ok(doc)
    }

    fn parse_word97(
        mut container: crate::cfb_open::Container<'_>,
        word_document: Vec<u8>,
        fib: fib::Fib,
    ) -> Result<Document> {
        let table = read_stream(&mut container, &format!("/{}", fib.table_stream))?;
        // Only documents with inline pictures have one.
        let data = read_stream(&mut container, "/Data").unwrap_or_default();

        let pieces = text::parse_clx(&table, fib.clx)?;
        let chars = text::read_chars(&word_document, &pieces, 0, fib.ccp_text)?;
        let papx = props::read_papx(&word_document, &table, fib.plcf_bte_papx)?;
        let chpx = chars::read_chpx(&word_document, &table, fib.plcf_bte_chpx)?;
        let styles = props::read_styles(&table, fib.stshf);
        let fonts = fonts::read_font_names(&table, fib.sttbf_ffn);
        let list_table = lists::read_lists(&table, fib.plf_lst, fib.plf_lfo);

        // Floating pictures: the shapes of the main drawing, anchored by drawn-object characters.
        let drawing = shapes::read(&word_document, &table, fib.plc_spa_mom, fib.dgg_info);

        // Footnotes follow the main text; endnotes follow the footnote, header and comment
        // stories. Each is listed by the position of its reference and the range of its text.
        let read_notes = |refs: Vec<u32>, txt: FcLcb, story: u32, marker: &str| {
            let txt = plc_positions(&table, txt, 0);
            let mut notes = Vec::with_capacity(refs.len());
            // The last position is where the text ends, and refers to nothing.
            let refs = refs.split_last().map_or(&[][..], |(_, refs)| refs);
            for (i, &cp) in refs.iter().enumerate() {
                let (Some(&from), Some(&to)) = (txt.get(i), txt.get(i + 1)) else {
                    break;
                };
                let chars = text::read_chars(
                    &word_document,
                    &pieces,
                    story.saturating_add(from),
                    story.saturating_add(to.max(from)),
                )?;
                let text = note_text(&chars, |fc| shown_as(&papx, &chpx, &styles, fc).hidden);
                notes.push(Note {
                    cp,
                    label: format!("{marker}{}", i + 1),
                    text,
                    comment: None,
                });
            }
            Ok::<_, Error>(notes)
        };
        let footnote_refs = plc_positions(&table, fib.plcffnd_ref, FRD_SIZE);
        let footnotes = read_notes(footnote_refs, fib.plcffnd_txt, fib.ccp_text, "")?;
        let endnote_story = [fib.ccp_ftn, fib.ccp_hdd, fib.ccp_atn]
            .into_iter()
            .fold(fib.ccp_text, u32::saturating_add);
        let endnote_refs = plc_positions(&table, fib.plcfend_ref, FRD_SIZE);
        let endnotes = read_notes(endnote_refs, fib.plcfend_txt, endnote_story, "e")?;
        let comment_story = [fib.ccp_ftn, fib.ccp_hdd]
            .into_iter()
            .fold(fib.ccp_text, u32::saturating_add);
        let comment_refs = plc_positions(&table, fib.plcfand_ref, ATRD_SIZE);
        let authors = comment_authors(&table, fib.plcfand_ref, fib.grp_xst_atn_owners);
        let mut comments = read_notes(comment_refs, fib.plcfand_txt, comment_story, "c")?;
        for (i, note) in comments.iter_mut().enumerate() {
            let author = authors.get(i).cloned().flatten();
            note.comment = Some(Comment { author });
        }
        // A reference stands for the text of its note; to a comment that has none, for nothing.
        comments.retain(|note| !note.text.runs.is_empty());

        let mut doc = Document::new();
        doc.format = FormatType::Doc;
        doc.metadata = crate::summary::read(&mut container);
        let mut section = Section::new(0);
        let notes: Vec<&Note> = footnotes.iter().chain(&endnotes).chain(&comments).collect();
        let mut assembler =
            Assembler::new(&papx, &chpx, &styles, &fonts, &list_table, &notes, &data)
                .with_drawing(&drawing);
        for block in assembler.run(&chars) {
            section.add_block(block);
        }
        for (id, resource) in assembler.resources {
            doc.add_resource(id, resource);
        }
        // Note bodies close the section, as the .docx reader writes them.
        for note in notes.iter().filter(|n| !n.text.runs.is_empty()) {
            section.add_block(Block::Note {
                comment: note.comment.clone(),
                label: note.label.clone(),
                content: vec![note.text.clone()],
            });
        }
        // The first section's headers and footers — the stories Word shows on odd pages,
        // which are every page's unless the document asks for different ones.
        let hdd = plc_positions(&table, fib.plcf_hdd, 0);
        let story = fib.ccp_text.saturating_add(fib.ccp_ftn);
        let read_story = |index: usize| -> Result<Option<Vec<Paragraph>>> {
            let (Some(&from), Some(&to)) = (hdd.get(index), hdd.get(index + 1)) else {
                return Ok(None);
            };
            let chars = text::read_chars(
                &word_document,
                &pieces,
                story.saturating_add(from),
                story.saturating_add(to.max(from)),
            )?;
            let paragraphs =
                story_paragraphs(&chars, |fc| shown_as(&papx, &chpx, &styles, fc).hidden);
            Ok((!paragraphs.is_empty()).then_some(paragraphs))
        };
        section.header = read_story(HDD_ODD_HEADER)?;
        section.footer = read_story(HDD_ODD_FOOTER)?;
        doc.add_section(section);
        Ok(doc)
    }
}

fn read_stream(container: &mut crate::cfb_open::Container<'_>, name: &str) -> Result<Vec<u8>> {
    let mut stream = container.open_stream(name).map_err(|_| {
        Error::InvalidData(format!(
            "Word document: the {} stream is missing",
            name.trim_start_matches('/')
        ))
    })?;
    let mut data = Vec::new();
    stream.read_to_end(&mut data)?;
    Ok(data)
}

/// Positions in `PlcfHdd`: six note separator stories, then six stories per section — even
/// header, odd header, even footer, odd footer, first-page header, first-page footer.
const HDD_ODD_HEADER: usize = 7;
const HDD_ODD_FOOTER: usize = 9;

/// The properties of the character at `fc`, with whether it is hidden decided over its
/// character style and the style of its paragraph.
fn shown_as(papx: &PapxIndex, chpx: &ChpxIndex, styles: &[StyleInfo], fc: u32) -> CharProps {
    let props = chpx.at(fc);
    let of = |istd: u16| styles.get(istd as usize).and_then(|style| style.hidden);
    let by_style = props
        .istd
        .and_then(of)
        .or_else(|| of(papx.at(fc).map_or(0, |para| para.istd)))
        .unwrap_or(false);
    props.resolved(by_style)
}

/// A line of text as it is read, each run of whitespace one space and none at its ends: runs, a
/// new one where hidden text begins or ends.
#[derive(Default)]
struct Line {
    runs: Vec<TextRun>,
    /// Whitespace waiting for the text after it, and whether all of it is hidden.
    space: Option<bool>,
}

impl Line {
    fn push(&mut self, ch: char, hidden: bool) {
        if ch.is_whitespace() {
            self.space = Some(self.space.unwrap_or(true) && hidden);
            return;
        }
        if let Some(space_hidden) = self.space.take() {
            if !self.runs.is_empty() {
                self.append(' ', space_hidden);
            }
        }
        self.append(ch, hidden);
    }

    fn append(&mut self, ch: char, hidden: bool) {
        match self.runs.last_mut() {
            Some(run) if run.style.hidden == hidden => run.text.push(ch),
            _ => {
                let mut run = TextRun::plain(ch);
                run.style.hidden = hidden;
                self.runs.push(run);
            }
        }
    }

    fn into_paragraph(self) -> Paragraph {
        Paragraph {
            runs: self.runs,
            ..Paragraph::default()
        }
    }
}

/// The characters outside the instructions of fields: of a field, its result is the text.
fn without_instructions(chars: &[DocChar]) -> impl Iterator<Item = &DocChar> {
    // Each open field: whether its result has started.
    let mut fields: Vec<bool> = Vec::new();
    chars.iter().filter(move |c| {
        match c.ch {
            FIELD_BEGIN => fields.push(false),
            FIELD_SEPARATOR => {
                if let Some(in_result) = fields.last_mut() {
                    *in_result = true;
                }
            }
            FIELD_END => {
                fields.pop();
            }
            _ => return fields.iter().all(|in_result| *in_result),
        }
        false
    })
}

/// A header or footer story as paragraphs: field instructions dropped, results kept, control
/// characters left out.
fn story_paragraphs(chars: &[DocChar], hidden: impl Fn(u32) -> bool) -> Vec<Paragraph> {
    let mut paragraphs = Vec::new();
    let mut line = Line::default();
    for c in without_instructions(chars) {
        match c.ch {
            PARAGRAPH_END | CELL_END => {
                paragraphs.push(std::mem::take(&mut line).into_paragraph());
            }
            '\t' | LINE_BREAK => line.push(' ', hidden(c.fc)),
            ch if (ch as u32) < 0x20 => {}
            ch => line.push(ch, hidden(c.fc)),
        }
    }
    paragraphs.push(line.into_paragraph());
    paragraphs.retain(|para| !para.runs.is_empty());
    paragraphs
}

/// A footnote, endnote or comment: where its reference is, its label, and its text.
struct Note {
    cp: u32,
    label: String,
    text: Paragraph,
    comment: Option<Comment>,
}

/// The data element of a footnote or endnote reference (`FRD`).
const FRD_SIZE: usize = 2;

/// The data element of a comment reference (`ATRDPre10`): the writer's initials in 20 bytes,
/// then the index of their name.
const ATRD_SIZE: usize = 30;
const ATRD_IBST: usize = 20;

/// Who wrote each comment, in the order of the references `refs`: the names are length-prefixed
/// UTF-16 strings (`GrpXstAtnOwners`), one after the other.
fn comment_authors(table: &[u8], refs: FcLcb, owners: FcLcb) -> Vec<Option<String>> {
    let range = |at: FcLcb| {
        let start = at.fc as usize;
        let end = start.checked_add(at.lcb as usize)?;
        table.get(start..end)
    };
    let u16_at = |data: &[u8], at: usize| {
        let bytes = data.get(at..at + 2)?;
        Some(u16::from_le_bytes([bytes[0], bytes[1]]))
    };
    let mut names = Vec::new();
    let mut rest = range(owners).unwrap_or_default();
    while let Some(units) = u16_at(rest, 0) {
        let Some(name) = rest.get(2..2 + usize::from(units) * 2) else {
            break;
        };
        rest = &rest[2 + name.len()..];
        let name: Vec<u16> = name
            .as_chunks::<2>()
            .0
            .iter()
            .copied()
            .map(u16::from_le_bytes)
            .collect();
        names.push(String::from_utf16_lossy(&name).trim().to_string());
    }
    let count = plc_positions(table, refs, ATRD_SIZE)
        .len()
        .saturating_sub(1);
    let data = range(refs).unwrap_or_default();
    (0..count)
        .map(|i| {
            let index = u16_at(data, 4 * (count + 1) + i * ATRD_SIZE + ATRD_IBST)?;
            let name = names.get(usize::from(index))?;
            (!name.is_empty()).then(|| name.clone())
        })
        .collect()
}

/// The character positions of a `PLC` whose data elements are `data_size` bytes each — its
/// `n + 1` positions, the data being what this reader does not need. An unreadable one is
/// empty: notes are read where they can be, never at the cost of the body text.
fn plc_positions(table: &[u8], plc: FcLcb, data_size: usize) -> Vec<u32> {
    let start = plc.fc as usize;
    let Some(data) = start
        .checked_add(plc.lcb as usize)
        .and_then(|end| table.get(start..end))
    else {
        return Vec::new();
    };
    if data.len() < 4 || (data.len() - 4) % (4 + data_size) != 0 {
        return Vec::new();
    }
    let n = (data.len() - 4) / (4 + data_size);
    (0..=n)
        .map(|i| u32::from_le_bytes(data[i * 4..i * 4 + 4].try_into().unwrap()))
        .collect()
}

/// A note's text on one line: its own reference mark and control characters dropped,
/// paragraph marks read as spaces.
fn note_text(chars: &[DocChar], hidden: impl Fn(u32) -> bool) -> Paragraph {
    let mut out = Line::default();
    for c in without_instructions(chars) {
        match c.ch {
            // A mark between two paragraphs keeps them apart, whether or not it is shown.
            PARAGRAPH_END | CELL_END | LINE_BREAK => out.push(' ', false),
            '\t' => out.push(' ', hidden(c.fc)),
            ch if (ch as u32) < 0x20 => {}
            ch => out.push(ch, hidden(c.fc)),
        }
    }
    out.into_paragraph()
}

/// A field being read: its instruction text, and whether its result has started.
struct OpenField {
    instruction: String,
    in_result: bool,
    hyperlink: bool,
}

/// Turns the character stream into blocks, one paragraph mark at a time.
struct Assembler<'a> {
    papx: &'a PapxIndex,
    chpx: &'a ChpxIndex,
    styles: &'a [StyleInfo],
    fonts: &'a [String],
    lists: &'a ListTable,
    counter: ListCounter,
    notes: &'a [&'a Note],
    /// The `Data` stream, and the pictures read from it so far.
    data: &'a [u8],
    /// The floating pictures of the main drawing, and the resource each became.
    drawing: Option<&'a Drawing>,
    drawn: HashMap<usize, String>,
    resources: Vec<(String, Resource)>,
    images: Vec<InlineImage>,
    /// The character properties of the run being read.
    props: CharProps,
    blocks: Vec<Block>,
    /// The paragraph being read.
    runs: Vec<TextRun>,
    text: String,
    hyperlink: Option<String>,
    /// Whether the text being read is a link's -- to an address (`hyperlink`) or to a bookmark.
    in_link: bool,
    fields: Vec<OpenField>,
    /// The table being read: finished rows, the row being read, the cell being read.
    rows: Vec<Row>,
    /// The column boundaries of each row of `rows` (empty when the row carried none).
    row_edges: Vec<Vec<i16>>,
    /// How each cell of each row of `rows` takes part in a vertical merge.
    row_merges: Vec<Vec<VertMerge>>,
    cells: Vec<Cell>,
    cell: Vec<Paragraph>,
}

impl<'a> Assembler<'a> {
    fn new(
        papx: &'a PapxIndex,
        chpx: &'a ChpxIndex,
        styles: &'a [StyleInfo],
        fonts: &'a [String],
        lists: &'a ListTable,
        notes: &'a [&'a Note],
        data: &'a [u8],
    ) -> Self {
        Self {
            papx,
            chpx,
            styles,
            fonts,
            lists,
            counter: ListCounter::default(),
            notes,
            data,
            drawing: None,
            drawn: HashMap::new(),
            resources: Vec::new(),
            images: Vec::new(),
            props: CharProps::default(),
            blocks: Vec::new(),
            runs: Vec::new(),
            text: String::new(),
            hyperlink: None,
            in_link: false,
            fields: Vec::new(),
            rows: Vec::new(),
            row_edges: Vec::new(),
            row_merges: Vec::new(),
            cells: Vec::new(),
            cell: Vec::new(),
        }
    }

    /// Read the floating pictures of `drawing` where their anchors stand.
    fn with_drawing(mut self, drawing: &'a Drawing) -> Self {
        self.drawing = Some(drawing);
        self
    }

    fn run(&mut self, chars: &[DocChar]) -> Vec<Block> {
        for c in chars {
            match c.ch {
                FIELD_BEGIN => {
                    self.fields.push(OpenField {
                        instruction: String::new(),
                        in_result: false,
                        hyperlink: false,
                    });
                }
                FIELD_SEPARATOR => self.separate_field(),
                FIELD_END => self.end_field(),
                // Instruction text is not document text.
                _ if self.in_instruction() => {
                    if let Some(field) = self.fields.last_mut() {
                        field.instruction.push(c.ch);
                    }
                }
                PARAGRAPH_END | CELL_END => self.end_paragraph(c.ch, c.fc),
                PAGE_BREAK => {
                    self.flush_run();
                    match self.runs.last_mut() {
                        Some(run) if !run.style.hidden => run.page_break = true,
                        // A page break shows wherever it stands: beside hidden text it is a
                        // run of its own.
                        Some(_) => self.runs.push(TextRun {
                            page_break: true,
                            ..TextRun::default()
                        }),
                        None => {
                            self.close_table();
                            self.blocks.push(Block::PageBreak);
                        }
                    }
                }
                LINE_BREAK => {
                    self.flush_run();
                    let hidden = self.props_at(c.fc).hidden;
                    match self.runs.last_mut() {
                        Some(run) if run.style.hidden == hidden => run.line_break = true,
                        Some(_) => {
                            let mut run = TextRun {
                                line_break: true,
                                ..TextRun::default()
                            };
                            run.style.hidden = hidden;
                            self.runs.push(run);
                        }
                        None => {}
                    }
                }
                PICTURE => self.picture(c.fc),
                DRAWN_OBJECT => self.floating(c.cp, c.fc),
                NOTE_REFERENCE | COMMENT_REFERENCE => {
                    if let Some(note) = self.notes.iter().find(|n| n.cp == c.cp) {
                        self.flush_run();
                        let mut run = TextRun::note_reference(note.label.clone());
                        run.style.hidden = self.props_at(c.fc).hidden;
                        self.runs.push(run);
                    }
                }
                OPTIONAL_HYPHEN => {}
                // Anchors of pictures and drawn objects, and other control characters, carry no
                // text.
                ch if ch != '\t' && ch != NON_BREAKING_HYPHEN && (ch as u32) < 0x20 => {}
                ch => self.push_char(ch, c.fc),
            }
        }
        // Text after the last paragraph mark still belongs to the document.
        if !self.runs.is_empty() || !self.text.is_empty() {
            self.end_paragraph(PARAGRAPH_END, u32::MAX);
        }
        self.close_table();
        std::mem::take(&mut self.blocks)
    }

    /// A floating picture: its bytes become a resource (once, however many anchors show it), and
    /// the paragraph holding the anchor references it.
    fn floating(&mut self, cp: u32, fc: u32) {
        let hidden = self.props_at(fc).hidden;
        let Some(drawing) = self.drawing else {
            return;
        };
        let Some(anchor) = drawing.at(cp) else {
            return;
        };
        let id = match self.drawn.get(&anchor.picture) {
            Some(id) => id.clone(),
            None => {
                let (bytes, extension) = &drawing.pictures[anchor.picture];
                let id = format!("image{}", self.resources.len() + 1);
                let resource = Resource::image(bytes.clone(), Some(format!("{id}.{extension}")));
                self.resources.push((id.clone(), resource));
                self.drawn.insert(anchor.picture, id.clone());
                id
            }
        };
        self.images.push(InlineImage {
            resource_id: id,
            alt_text: anchor.alt_text.clone(),
            width: None,
            height: None,
            hidden,
        });
    }

    /// An inline picture: its bytes become a resource, and the paragraph references it.
    fn picture(&mut self, fc: u32) {
        let props = self.props_at(fc);
        let Some(picture) = props
            .picture
            .and_then(|offset| super::pictures::read(self.data, offset))
        else {
            return;
        };
        let id = format!("image{}", self.resources.len() + 1);
        let mut resource =
            Resource::image(picture.data, Some(format!("{id}.{}", picture.extension)));
        resource.alt_text = picture.alt_text.clone();
        self.images.push(InlineImage {
            resource_id: id.clone(),
            alt_text: picture.alt_text,
            width: None,
            height: None,
            hidden: props.hidden,
        });
        self.resources.push((id, resource));
    }

    fn props_at(&self, fc: u32) -> CharProps {
        shown_as(self.papx, self.chpx, self.styles, fc)
    }

    /// Append a character of document text, starting a new run where its formatting changes.
    fn push_char(&mut self, ch: char, fc: u32) {
        let props = self.props_at(fc);
        if props != self.props {
            self.flush_run();
            self.props = props;
        }
        self.text.push(match ch {
            NON_BREAKING_HYPHEN => '-',
            _ => props
                .symbol
                .and_then(|(font, code)| {
                    crate::symbol_font::resolve(
                        self.fonts.get(font as usize).map(String::as_str),
                        code,
                    )
                })
                .unwrap_or(ch),
        });
    }

    fn in_instruction(&self) -> bool {
        self.fields.iter().any(|f| !f.in_result)
    }

    fn separate_field(&mut self) {
        let Some(field) = self.fields.last_mut() else {
            return;
        };
        field.in_result = true;
        if let Some(target) = crate::fields::hyperlink_target(&field.instruction) {
            field.hyperlink = true;
            self.flush_run();
            self.in_link = true;
            // A bookmark in the document has no anchor in the output to point at.
            self.hyperlink = match target {
                crate::fields::LinkTarget::Address(address) => Some(address),
                crate::fields::LinkTarget::Bookmark(_) => None,
            };
        }
    }

    fn end_field(&mut self) {
        if let Some(field) = self.fields.pop() {
            if field.hyperlink {
                self.flush_run();
                self.hyperlink = None;
                self.in_link = false;
            }
        }
    }

    fn flush_run(&mut self) {
        if self.text.is_empty() {
            return;
        }
        let text = std::mem::take(&mut self.text);
        let p = self.props;
        let mut run = TextRun::styled(
            text,
            TextStyle {
                bold: p.bold,
                italic: p.italic,
                underline: p.underline,
                strikethrough: p.strike,
                superscript: p.superscript,
                subscript: p.subscript,
                hidden: p.hidden,
                ..TextStyle::default()
            },
        );
        if self.in_link {
            run.style = run.style.in_link();
        }
        run.hyperlink = self.hyperlink.clone();
        run.revision = if p.deleted {
            RevisionType::Deleted
        } else if p.inserted {
            RevisionType::Inserted
        } else {
            RevisionType::None
        };
        self.runs.push(run);
    }

    fn take_paragraph(&mut self, props: Option<&ParaProps>, mark: u32) -> Paragraph {
        self.flush_run();
        let mut paragraph = Paragraph::new();
        paragraph.runs = std::mem::take(&mut self.runs);
        paragraph.images = std::mem::take(&mut self.images);
        if let Some(props) = props {
            let style = self.styles.get(props.istd as usize);
            let ilfo = props.ilfo.or(style.and_then(|s| s.ilfo)).unwrap_or(0);
            let ilvl = props.ilvl.or(style.and_then(|s| s.ilvl)).unwrap_or(0);
            // A paragraph hidden whole, mark and all, is no item: it uses up no number.
            let hidden =
                self.props_at(mark).hidden && paragraph.runs.iter().all(|run| run.style.hidden);
            if let Some(level) = (ilfo > 0 && !hidden)
                .then(|| self.lists.level(ilfo, ilvl))
                .flatten()
            {
                let number = self.counter.next(&level, ilvl);
                paragraph.list_info = Some(ListInfo {
                    list_type: level.kind,
                    level: ilvl,
                    number: (level.kind == ListType::Numbered).then_some(number),
                    marker_text: self.lists.marker_text(
                        &self.counter,
                        self.fonts,
                        level.lsid,
                        ilvl,
                    ),
                    marker_image: None,
                });
            }
            paragraph.heading = self.heading_of(props);
            if let Some(style) = style {
                if !style.name.is_empty() {
                    paragraph.style_name = Some(style.name.clone());
                }
            }
        }
        paragraph
    }

    fn heading_of(&self, props: &ParaProps) -> HeadingLevel {
        if props.in_table {
            return HeadingLevel::None;
        }
        let level = match props.outline_level {
            Some(level) if level < 9 => Some(level + 1),
            _ => self
                .styles
                .get(props.istd as usize)
                .and_then(StyleInfo::heading_level),
        };
        level.map_or(HeadingLevel::None, HeadingLevel::from_number)
    }

    fn end_paragraph(&mut self, mark: char, fc: u32) {
        let props = self.papx.at(fc).cloned();
        let in_table = props.as_ref().is_some_and(|p| p.in_table);
        let row_end = props.as_ref().is_some_and(|p| p.row_end);
        let inner_row_end = props.as_ref().is_some_and(|p| p.inner_row_end);
        let paragraph = self.take_paragraph(props.as_ref(), fc);

        if !in_table {
            self.close_table();
            if !paragraph.is_empty() {
                self.blocks.push(Block::Paragraph(paragraph));
            }
            return;
        }
        if props.as_ref().is_some_and(|p| p.depth > 1) {
            // A nested table is read as paragraphs of the cell that holds it; its row-end
            // marks carry no text.
            if !inner_row_end && !paragraph.is_empty() {
                self.cell.push(paragraph);
            }
            return;
        }
        if row_end {
            // The row-end mark holds no text; it closes the row. Its cells were closed by
            // their own marks -- anything left over had none.
            if !self.cell.is_empty() {
                self.close_cell();
            }
            let cells = std::mem::take(&mut self.cells);
            if !cells.is_empty() {
                let mut row = Row::new();
                row.cells = cells;
                self.rows.push(row);
                let (edges, merges) = props
                    .map(|p| (p.row_edges, p.row_merges))
                    .unwrap_or_default();
                self.row_edges.push(edges);
                self.row_merges.push(merges);
            }
            return;
        }
        if !paragraph.is_empty() {
            self.cell.push(paragraph);
        }
        if mark == CELL_END {
            self.close_cell();
        }
    }

    fn close_cell(&mut self) {
        let mut cell = Cell::new();
        cell.content = std::mem::take(&mut self.cell);
        self.cells.push(cell);
    }

    fn close_table(&mut self) {
        if !self.cell.is_empty() || !self.cells.is_empty() {
            self.close_cell();
            let mut row = Row::new();
            row.cells = std::mem::take(&mut self.cells);
            self.rows.push(row);
            self.row_edges.push(Vec::new());
            self.row_merges.push(Vec::new());
        }
        if self.rows.is_empty() {
            return;
        }
        let edges = std::mem::take(&mut self.row_edges);
        let merges = std::mem::take(&mut self.row_merges);
        span_columns(&mut self.rows, &edges);
        merge_rows(&mut self.rows, &edges, &merges);
        let mut table = Table::new();
        for row in std::mem::take(&mut self.rows) {
            table.add_row(row);
        }
        self.blocks.push(Block::Table(table));
    }
}

/// Joins the cells of a vertical merge: a cell that continues the range above is dropped from
/// its row, and the cell that started the range spans one more row for each.
///
/// Cells are matched by the left boundary of their column, not by their place in the row — a
/// row may state more cells than the one that started the range. A range ends at the first row
/// without a continuing cell in its column. A continuing cell with no range above it, or in a
/// row whose boundaries were not read, is an ordinary cell; text a dropped cell holds moves to
/// the cell that started the range. Must run after [`span_columns`], which needs every cell.
fn merge_rows(rows: &mut [Row], edges: &[Vec<i16>], merges: &[Vec<VertMerge>]) {
    // Left boundary of a column -> the (row, cell) that started the range open in it.
    let mut open: HashMap<i16, (usize, usize)> = HashMap::new();
    let mut dropped: Vec<(usize, usize)> = Vec::new();
    for r in 0..rows.len() {
        let cells = rows[r].cells.len();
        let (Some(edges), Some(merges)) = (edges.get(r), merges.get(r)) else {
            open.clear();
            continue;
        };
        if edges.len() != cells + 1 || merges.len() != cells {
            open.clear();
            continue;
        }
        let lefts = &edges[..cells];
        // A range whose column has no cell of its own boundary in this row is over.
        open.retain(|left, _| lefts.contains(left));
        for (i, (&left, merge)) in lefts.iter().zip(merges).enumerate() {
            match merge {
                VertMerge::Restart => {
                    open.insert(left, (r, i));
                }
                VertMerge::Continue => match open.get(&left) {
                    Some(&(origin_row, origin_cell)) => {
                        let moved = std::mem::take(&mut rows[r].cells[i].content);
                        let origin = &mut rows[origin_row].cells[origin_cell];
                        origin.row_span += 1;
                        origin.content.extend(
                            moved
                                .into_iter()
                                .filter(|p| !p.text_with_hidden().trim().is_empty()),
                        );
                        dropped.push((r, i));
                    }
                    None => {
                        open.remove(&left);
                    }
                },
                VertMerge::None => {
                    open.remove(&left);
                }
            }
        }
    }
    // Back to front, so removing a cell moves none that is still to be removed.
    for &(r, i) in dropped.iter().rev() {
        rows[r].cells.remove(i);
    }
}

/// Gives each cell the number of columns it covers.
///
/// A horizontal merge is not marked in a Word 97-2003 table: each row states where its own
/// cells end (`rgdxaCenter`), so a row with fewer, wider cells simply has fewer boundaries.
/// The table's columns are every boundary any row states; a cell covers the columns between
/// its two boundaries -- how Apache POI's HTML converter reads it. A row whose boundaries do
/// not match its cells (damage, a row-end mark that stated none) is left as it was.
fn span_columns(rows: &mut [Row], edges: &[Vec<i16>]) {
    let usable = |row: &Row, edges: &[i16]| edges.len() == row.cells.len() + 1;
    let mut columns: Vec<i16> = rows
        .iter()
        .zip(edges)
        .filter(|(row, edges)| usable(row, edges))
        .flat_map(|(_, edges)| edges.iter().copied())
        .collect();
    columns.sort_unstable();
    columns.dedup();
    for (row, edges) in rows.iter_mut().zip(edges) {
        if !usable(row, edges) {
            continue;
        }
        for (cell, bounds) in row.cells.iter_mut().zip(edges.windows(2)) {
            let (Ok(left), Ok(right)) = (
                columns.binary_search(&bounds[0]),
                columns.binary_search(&bounds[1]),
            ) else {
                continue;
            };
            if right > left + 1 {
                cell.col_span = u32::try_from(right - left).unwrap_or(1);
            }
        }
    }
}
