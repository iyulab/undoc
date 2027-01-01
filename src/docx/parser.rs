//! DOCX parser implementation.

use std::collections::HashMap;

use crate::charts;
use crate::container::OoxmlContainer;
use crate::error::{Error, Result};
use crate::model::{
    Block, Cell, CellAlignment, Comment, Document, InlineImage, ListInfo, ListType, Metadata,
    Paragraph, Resource, RevisionType, Row, Section, Table, TextAlignment, TextRun, TextStyle,
    VerticalAlignment,
};

use crate::symbol_font;

use super::math::MathReader;
use super::numbering::NumberingMap;
use super::styles::{Style, StyleMap};

/// Parser for DOCX (Word) documents.
pub struct DocxParser {
    container: OoxmlContainer,
    styles: StyleMap,
    numbering: NumberingMap,
    relationships: crate::container::Relationships,
    /// Footnote id → plain text content
    footnotes: HashMap<String, Paragraph>,
    /// Endnote id → plain text content
    endnotes: HashMap<String, Paragraph>,
    /// Comment id → its text and who wrote it
    comments: HashMap<String, (Paragraph, Comment)>,
    /// How many diagrams could not be read.
    unread_diagrams: usize,
}

impl DocxParser {
    /// Open a DOCX file for parsing.
    #[cfg(not(target_arch = "wasm32"))]
    pub fn open(path: impl AsRef<std::path::Path>) -> Result<Self> {
        let container = OoxmlContainer::open(path)?;
        Self::from_container(container)
    }

    /// Create a parser from bytes.
    pub fn from_bytes(data: Vec<u8>) -> Result<Self> {
        let container = OoxmlContainer::from_bytes(data)?;
        Self::from_container(container)
    }

    /// Create a parser from a container.
    fn from_container(container: OoxmlContainer) -> Result<Self> {
        // Parse styles — absent is OK, malformed bytes must surface.
        let styles = match container.read_xml_optional("word/styles.xml")? {
            Some(xml) => StyleMap::parse(&xml)?,
            None => StyleMap::default(),
        };

        // Parse numbering — absent is OK, malformed bytes must surface.
        let numbering = match container.read_xml_optional("word/numbering.xml")? {
            Some(xml) => NumberingMap::parse(&xml)?,
            None => NumberingMap::default(),
        };

        // Parse document relationships when present.
        //
        // Text-only DOCX files can omit document.xml.rels entirely, so keep
        // extraction best-effort and only use relationships for linked assets
        // such as images, charts, headers/footers, and hyperlinks.
        let relationships = container.read_optional_relationships_for_part("word/document.xml")?;

        // Parse footnotes — absent is OK, malformed bytes must surface.
        let footnotes = match container.read_xml_optional("word/footnotes.xml")? {
            Some(xml) => parse_notes_xml(&xml, "w:footnote", &styles),
            None => HashMap::new(),
        };

        // Parse endnotes — absent is OK, malformed bytes must surface.
        let endnotes = match container.read_xml_optional("word/endnotes.xml")? {
            Some(xml) => parse_notes_xml(&xml, "w:endnote", &styles),
            None => HashMap::new(),
        };

        // Parse comments — absent is OK, malformed bytes must surface.
        let comments = match container.read_xml_optional("word/comments.xml")? {
            Some(xml) => {
                let mut authors = comment_authors(&xml);
                parse_notes_xml(&xml, "w:comment", &styles)
                    .into_iter()
                    .map(|(id, text)| {
                        let author = authors.remove(&id);
                        (id, (text, Comment { author }))
                    })
                    .collect()
            }
            None => HashMap::new(),
        };

        Ok(Self {
            container,
            styles,
            numbering,
            relationships,
            footnotes,
            endnotes,
            comments,
            unread_diagrams: 0,
        })
    }

    /// Parse the document and return a Document model.
    pub fn parse(&mut self) -> Result<Document> {
        let mut doc = Document::new();
        doc.format = crate::detect::FormatType::Docx;

        // Parse metadata
        doc.metadata = self.parse_metadata()?;

        self.unread_diagrams = 0;

        // Parse main document content
        let mut main_section = self.parse_document_xml()?;

        // Parse charts and add as tables for RAG-ready output
        let chart_tables = self.parse_charts()?;
        for table in chart_tables {
            main_section.add_block(Block::Table(table));
        }

        // Append footnote definitions at end of section
        if !self.footnotes.is_empty() {
            let mut ids: Vec<&String> = self.footnotes.keys().collect();
            ids.sort_by(|a, b| {
                a.parse::<u64>()
                    .unwrap_or(u64::MAX)
                    .cmp(&b.parse::<u64>().unwrap_or(u64::MAX))
            });
            for id in ids {
                if let Some(note) = self.footnotes.get(id) {
                    main_section.add_block(Block::Note {
                        comment: None,
                        label: id.clone(),
                        content: vec![note.clone()],
                    });
                }
            }
        }

        // Append endnote definitions at end of section
        if !self.endnotes.is_empty() {
            let mut ids: Vec<&String> = self.endnotes.keys().collect();
            ids.sort_by(|a, b| {
                a.parse::<u64>()
                    .unwrap_or(u64::MAX)
                    .cmp(&b.parse::<u64>().unwrap_or(u64::MAX))
            });
            for id in ids {
                if let Some(note) = self.endnotes.get(id) {
                    main_section.add_block(Block::Note {
                        comment: None,
                        label: format!("e{id}"),
                        content: vec![note.clone()],
                    });
                }
            }
        }

        // Append the comments' text at end of section
        let mut comments: Vec<_> = self.comments.iter().collect();
        comments.sort_by_key(|(id, _)| (id.parse::<u64>().unwrap_or(u64::MAX), *id));
        for (id, (text, comment)) in comments {
            main_section.add_block(Block::Note {
                label: format!("c{id}"),
                content: vec![text.clone()],
                comment: Some(comment.clone()),
            });
        }

        // The page background picture (`w:background` with a VML fill) is drawn on every
        // page; it is referenced from the section, not placed in the text.
        let xml = self.container.read_xml_optional("word/document.xml")?;
        let xml = xml.unwrap_or_default();
        main_section.unread_objects =
            crate::drawing::unread_objects(&xml, true) + self.unread_diagrams;
        main_section.background_image = crate::drawing::background_picture(&xml)
            .filter(|id| self.relationships.by_id.contains_key(id));

        doc.add_section(main_section);

        // Extract resources (images)
        self.extract_resources(&mut doc)?;

        Ok(doc)
    }

    /// Stream document sections one at a time via a callback.
    ///
    /// DOCX has a single logical document but may contain multiple sections via
    /// page-section breaks.  The entire document is parsed upfront and each
    /// section is delivered as a [`SectionParsed`](crate::streaming::ParseEvent) event.
    #[cfg(not(target_arch = "wasm32"))]
    pub fn for_each_section<F>(
        &mut self,
        opts: crate::streaming::SectionStreamOptions,
        f: F,
    ) -> crate::error::Result<()>
    where
        F: FnMut(crate::streaming::ParseEvent<'_>) -> std::ops::ControlFlow<()>,
    {
        let metadata = self.parse_metadata()?;
        crate::streaming::emit_parsed_document(self.parse(), Some(metadata), opts, f)
    }

    /// Parse document metadata from docProps/core.xml.
    fn parse_metadata(&self) -> Result<Metadata> {
        // Use shared metadata parsing from container
        self.container.parse_core_metadata()
    }

    /// Parse charts from word/charts/ and convert to tables for RAG-ready output.
    fn parse_charts(&self) -> Result<Vec<Table>> {
        let mut tables = Vec::new();

        // The document's charts are the parts its chart relationships name (ECMA-376 Part 1,
        // 21.2): not a relationship of another kind whose type mentions charts (`chartEx`), and
        // not one pointing outside the package.
        for (rel_type, rels) in &self.relationships.by_type {
            if !rel_type.ends_with("/chart") {
                continue;
            }

            for rel in rels.iter().filter(|rel| !rel.external) {
                let chart_path = OoxmlContainer::resolve_path("word/document.xml", &rel.target);

                // Read and parse chart XML
                let chart_xml = self.container.read_xml(&chart_path)?;
                let chart_data = charts::parse_chart_xml(&chart_xml)?;
                if !chart_data.is_empty() {
                    tables.push(chart_data.to_table());
                }
            }
        }

        Ok(tables)
    }

    /// Parse the main document.xml content.
    fn parse_document_xml(&mut self) -> Result<Section> {
        let xml = self.container.read_xml("word/document.xml")?;
        let mut section = Section::new(0);

        let mut reader = crate::decode::reader_for(&xml);
        // IMPORTANT: Don't trim text - preserve whitespace from xml:space="preserve" elements
        // This fixes the "DATE OF BIRTH" -> "DATEOFBIRTH" bug (GitHub Issue #2)
        reader.config_mut().trim_text(false);

        let mut buf = Vec::new();
        let mut in_body = false;
        let mut paragraph_xml = String::new();
        let mut table_xml = String::new();
        let mut in_paragraph = false;
        let mut para_depth: u32 = 0; // Track nested w:p depth (for text boxes)
        let mut table_depth: u32 = 0; // Track nested table depth
                                      // Every header/footer reference (default / first / even), in document order.
        let mut header_rids: Vec<String> = Vec::new();
        let mut footer_rids: Vec<String> = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    let name = e.name();
                    match name.as_ref() {
                        "w:body" => {
                            in_body = true;
                        }
                        "w:p" if in_body && table_depth == 0 && !in_paragraph => {
                            in_paragraph = true;
                            paragraph_xml.clear();
                            paragraph_xml.push_str("<w:p");
                            for attr in e.attributes().flatten() {
                                paragraph_xml.push_str(&format!(
                                    " {}=\"{}\"",
                                    attr.key.as_ref(),
                                    attr.value.as_ref()
                                ));
                            }
                            paragraph_xml.push('>');
                        }
                        // Only body-level tables enter table mode. A table nested
                        // inside a text box lives within a paragraph; it must stay
                        // in paragraph_xml so the text-box path extracts its text,
                        // otherwise table mode collects an empty shell (cell text is
                        // captured separately) and emits a spurious empty table.
                        "w:tbl" if in_body && !in_paragraph => {
                            if table_depth == 0 {
                                // Start collecting table XML
                                table_xml.clear();
                            }
                            table_depth += 1;
                            table_xml.push_str("<w:tbl>");
                        }
                        _ => {
                            if in_paragraph {
                                // Track nested w:p depth for text boxes
                                if name.as_ref() == "w:p" {
                                    para_depth += 1;
                                }
                                paragraph_xml.push('<');
                                paragraph_xml.push_str(name.as_ref());
                                for attr in e.attributes().flatten() {
                                    paragraph_xml.push_str(&format!(
                                        " {}=\"{}\"",
                                        attr.key.as_ref(),
                                        attr.value.as_ref()
                                    ));
                                }
                                paragraph_xml.push('>');
                            } else if table_depth > 0 {
                                table_xml.push('<');
                                table_xml.push_str(name.as_ref());
                                for attr in e.attributes().flatten() {
                                    table_xml.push_str(&format!(
                                        " {}=\"{}\"",
                                        attr.key.as_ref(),
                                        attr.value.as_ref()
                                    ));
                                }
                                table_xml.push('>');
                            }
                        }
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e)) => {
                    let name = e.name();
                    // Header/footer references live inside a w:sectPr, which may be
                    // either the final body-level sectPr OR a section-break sectPr
                    // nested in a paragraph's w:pPr. Collect them wherever they
                    // appear in the body (every type: default/first/even) so
                    // multi-section documents don't lose every section's
                    // header/footer text but the last.
                    if in_body
                        && table_depth == 0
                        && matches!(name.as_ref(), "w:headerReference" | "w:footerReference")
                    {
                        let mut r_id = String::new();
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "r:id" {
                                r_id = attr.value.to_string();
                            }
                        }
                        if !r_id.is_empty() {
                            if name.as_ref() == "w:headerReference" {
                                header_rids.push(r_id);
                            } else {
                                footer_rids.push(r_id);
                            }
                        }
                    } else if in_paragraph {
                        paragraph_xml.push('<');
                        paragraph_xml.push_str(name.as_ref());
                        for attr in e.attributes().flatten() {
                            paragraph_xml.push_str(&format!(
                                " {}=\"{}\"",
                                attr.key.as_ref(),
                                attr.value.as_ref()
                            ));
                        }
                        paragraph_xml.push_str("/>");
                    } else if table_depth > 0 {
                        table_xml.push('<');
                        table_xml.push_str(name.as_ref());
                        for attr in e.attributes().flatten() {
                            table_xml.push_str(&format!(
                                " {}=\"{}\"",
                                attr.key.as_ref(),
                                attr.value.as_ref()
                            ));
                        }
                        table_xml.push_str("/>");
                    }
                }
                Ok(quick_xml::events::Event::Text(ref e)) => {
                    if in_paragraph {
                        let text = crate::decode::decode_text_lossy(e);
                        paragraph_xml.push_str(&escape_xml(&text));
                    } else if table_depth > 0 {
                        let text = crate::decode::decode_text_lossy(e);
                        table_xml.push_str(&escape_xml(&text));
                    }
                }
                // quick-xml 0.40+ emits entity refs as separate events. This buffer
                // is re-serialized XML that gets parsed a second time, so re-emit
                // the resolved entity through escape_xml — the second pass then sees
                // "&amp;" again and decodes it via its own GeneralRef arm.
                Ok(quick_xml::events::Event::GeneralRef(ref e)) => {
                    let decoded = crate::decode::resolve_general_ref(e);
                    if in_paragraph {
                        paragraph_xml.push_str(&escape_xml(&decoded));
                    } else if table_depth > 0 {
                        table_xml.push_str(&escape_xml(&decoded));
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => {
                    let name = e.name();
                    match name.as_ref() {
                        "w:body" => {
                            in_body = false;
                        }
                        "w:p" if in_paragraph && table_depth == 0 && para_depth == 0 => {
                            paragraph_xml.push_str("</w:p>");
                            // Extract text box paragraphs before parsing the main paragraph
                            let textbox_paras = self.extract_textbox_paragraphs(&paragraph_xml);
                            if let Ok(para) = self.parse_paragraph(&paragraph_xml) {
                                section.add_block(Block::Paragraph(para));
                            }
                            // Add text box paragraphs as separate blocks
                            for tb_para in textbox_paras {
                                section.add_block(Block::Paragraph(tb_para));
                            }
                            in_paragraph = false;
                        }
                        "w:tbl" if table_depth > 0 => {
                            table_xml.push_str("</w:tbl>");
                            table_depth -= 1;
                            if table_depth == 0 {
                                // Finished collecting outermost table - now parse it
                                if let Ok(table) = self.parse_table(&table_xml) {
                                    section.add_block(Block::Table(table));
                                }
                            }
                        }
                        _ => {
                            if in_paragraph {
                                // Track nested w:p depth for text boxes
                                if name.as_ref() == "w:p" {
                                    para_depth = para_depth.saturating_sub(1);
                                }
                                paragraph_xml.push_str("</");
                                paragraph_xml.push_str(name.as_ref());
                                paragraph_xml.push('>');
                            } else if table_depth > 0 {
                                table_xml.push_str("</");
                                table_xml.push_str(name.as_ref());
                                table_xml.push('>');
                            }
                        }
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => {
                    return Err(Error::xml_parse_with_context(
                        e.to_string(),
                        "word/document.xml",
                    ))
                }
                _ => {}
            }
            buf.clear();
        }

        let body_style = self.styles.default_paragraph.as_deref();
        let body_face = body_style
            .and_then(|id| self.styles.get_resolved(id))
            .and_then(|style| style.run_props.font_name);
        extend_code_listings(&mut section.content, body_face.as_deref());

        // Resolve and parse header/footer from sectPr references. A single part
        // can be referenced by multiple section types, so parse each part once
        // (preserving document order) and merge the paragraphs into one list.
        section.header = self.resolve_header_footer_parts(&header_rids)?;
        section.footer = self.resolve_header_footer_parts(&footer_rids)?;

        Ok(section)
    }

    /// Resolve a relationship ID to a header/footer XML path and parse its paragraphs.
    ///
    /// Returns `Ok(None)` when the relationship is absent or the target part is
    /// missing, but surfaces malformed content (e.g. `Error::Encoding`) so that
    /// corrupted header/footer parts are not silently dropped.
    /// Resolve a set of header/footer relationship IDs (in document order) into a
    /// single merged paragraph list. Duplicate IDs (the same part referenced by
    /// several section types) are parsed only once. Returns `None` when nothing
    /// resolves to non-empty content, keeping `section.header/footer` absent.
    fn resolve_header_footer_parts(&mut self, rids: &[String]) -> Result<Option<Vec<Paragraph>>> {
        let mut seen = std::collections::HashSet::new();
        let mut merged: Vec<Paragraph> = Vec::new();
        for rid in rids {
            if !seen.insert(rid.as_str()) {
                continue;
            }
            if let Some(paragraphs) = self.parse_header_footer_by_rid(rid)? {
                merged.extend(paragraphs);
            }
        }
        Ok((!merged.is_empty()).then_some(merged))
    }

    fn parse_header_footer_by_rid(&mut self, rid: &str) -> Result<Option<Vec<Paragraph>>> {
        let Some(rel) = self.relationships.get(rid) else {
            return Ok(None);
        };
        let path = OoxmlContainer::resolve_path("word/document.xml", &rel.target);
        let Some(xml) = self.container.read_xml_optional(&path)? else {
            return Ok(None);
        };

        // A header/footer part has its OWN relationships namespace
        // (e.g. word/_rels/header1.xml.rels), independently numbered from the
        // body's. Swap them in while parsing so hyperlink/image r:ids resolve
        // against the correct part and can't collide with document.xml's rIds.
        let part_rels = self.container.read_optional_relationships_for_part(&path)?;
        let saved = std::mem::replace(&mut self.relationships, part_rels);
        let paragraphs = self.parse_header_footer_xml(&xml);
        self.relationships = saved;

        Ok(Some(paragraphs))
    }

    /// Parse a header or footer XML part (`w:hdr` / `w:ftr`) into a flat list of
    /// paragraphs.
    ///
    /// Header/footer XML shares the document body's structure, so this reuses the
    /// same building blocks as the body parser rather than a divergent text-only
    /// scan: [`Self::parse_paragraph`] for run text and formatting and
    /// [`Self::extract_textbox_paragraphs`] for text boxes (kept as separate
    /// paragraphs, matching body behaviour).
    ///
    /// The flat header/footer model (`Vec<Paragraph>`) cannot hold table
    /// structure, so tables are treated transparently: their structural tags
    /// (`w:tbl`/`w:tr`/`w:tc` and props) are skipped and each cell's paragraphs
    /// become loose paragraphs in document order. Because tables are transparent
    /// rather than parsed as a unit, *nested* tables recurse naturally and their
    /// text is never dropped.
    fn parse_header_footer_xml(&mut self, xml: &str) -> Vec<Paragraph> {
        let mut paragraphs = Vec::new();
        let mut reader = crate::decode::reader_for(xml);
        // Preserve whitespace (xml:space="preserve"), consistent with the body parser.
        reader.config_mut().trim_text(false);

        let mut buf = Vec::new();
        let mut paragraph_xml = String::new();
        let mut in_paragraph = false;
        let mut para_depth: u32 = 0; // Nested w:p depth (text boxes)

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    let name = e.name();
                    match name.as_ref() {
                        // A paragraph at any nesting depth (top level or inside a
                        // table cell). Table wrappers are transparent, so cell
                        // paragraphs start here just like top-level ones.
                        "w:p" if !in_paragraph => {
                            in_paragraph = true;
                            para_depth = 0;
                            paragraph_xml.clear();
                            push_start_tag(&mut paragraph_xml, e);
                        }
                        _ => {
                            if in_paragraph {
                                if name.as_ref() == "w:p" {
                                    para_depth += 1;
                                }
                                push_start_tag(&mut paragraph_xml, e);
                            }
                            // Outside a paragraph, table structural tags are
                            // ignored (descended into transparently).
                        }
                    }
                }
                // Content events only matter inside a paragraph; outside one (e.g.
                // between table cells) they are ignored.
                Ok(quick_xml::events::Event::Empty(ref e)) if in_paragraph => {
                    push_empty_tag(&mut paragraph_xml, e);
                }
                Ok(quick_xml::events::Event::Text(ref e)) if in_paragraph => {
                    let text = crate::decode::decode_text_lossy(e);
                    paragraph_xml.push_str(&escape_xml(&text));
                }
                // Re-emit resolved entities through escape_xml; the re-parse of this
                // buffer decodes them again (mirrors the body parser).
                Ok(quick_xml::events::Event::GeneralRef(ref e)) if in_paragraph => {
                    let decoded = crate::decode::resolve_general_ref(e);
                    paragraph_xml.push_str(&escape_xml(&decoded));
                }
                Ok(quick_xml::events::Event::End(ref e)) => {
                    let name = e.name();
                    match name.as_ref() {
                        "w:p" if in_paragraph && para_depth == 0 => {
                            paragraph_xml.push_str("</w:p>");
                            // Text boxes are pulled out first, as separate paragraphs.
                            let textbox_paras = self.extract_textbox_paragraphs(&paragraph_xml);
                            if let Ok(para) = self.parse_paragraph(&paragraph_xml) {
                                // Skip blank lines (e.g. spacer paragraphs), but keep
                                // internal whitespace intact — consistent with the body parser.
                                if !para.text_with_hidden().trim().is_empty() {
                                    paragraphs.push(para);
                                }
                            }
                            paragraphs.extend(textbox_paras);
                            in_paragraph = false;
                        }
                        _ => {
                            if in_paragraph {
                                if name.as_ref() == "w:p" {
                                    para_depth = para_depth.saturating_sub(1);
                                }
                                push_end_tag(&mut paragraph_xml, name.as_ref());
                            }
                        }
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }

        // Header/footer text is auxiliary: it must not enter the document heading
        // outline (a Heading paragraph style here would otherwise emit a stray `#`
        // in the rendered header/footer and mislead structure-aware consumers).
        // Run-level formatting (bold/italic/hyperlinks) is preserved.
        for para in &mut paragraphs {
            para.heading = crate::model::HeadingLevel::None;
        }

        paragraphs
    }

    /// Parse a single paragraph element.
    fn parse_paragraph(&mut self, xml: &str) -> Result<Paragraph> {
        let mut para = Paragraph::new();
        let mut reader = crate::decode::reader_for(xml);
        // Don't trim text - preserve whitespace from xml:space="preserve" elements
        reader.config_mut().trim_text(false);

        let mut buf = Vec::new();
        let mut in_ppr = false;
        let mut in_rpr = false;
        let mut in_run = false;
        let mut in_text = false; // Track w:t elements (regular text)
        let mut in_instr_text = false; // Track w:instrText elements (field codes to skip)
        let mut in_drawing = false; // Track w:drawing elements for images
        let mut drawing_hidden = false; // The drawing is not displayed (`wp:docPr hidden`)
        let mut in_pict = false; // Track w:pict/w:object elements for VML images
                                 // The tracked changes open around the text being read, innermost last. Text moved away is
                                 // a deletion where it was, and text moved here an insertion where it is.
        let mut revisions: Vec<RevisionType> = Vec::new();
        let mut mark_removed = false; // The paragraph mark itself is deleted or moved away
        let mut math = MathReader::default();
        // In an `m:oMathPara`: whether an equation of it has been read.
        let mut math_para: Option<bool> = None;
        let mut txbx_content_depth: u32 = 0; // Track w:txbxContent nesting (suppress text capture)
        let mut mc_fallback_depth: u32 = 0; // Track mc:Fallback nesting (skip entirely)
                                            // What each run starts from: the paragraph style's run properties, once `w:pStyle` is read.
        let mut run_base = TextStyle {
            hidden: hidden_by_style(&self.styles, None),
            ..TextStyle::default()
        };
        // Whether the paragraph mark is hidden, where its own properties say.
        let mut mark_hidden: Option<bool> = None;
        // The outline level the paragraph sets itself, over its style's.
        let mut own_level: Option<u8> = None;
        // Inside the formatting a tracked change replaced (`w:pPrChange`, `w:rPrChange`).
        let mut replaced_depth: u32 = 0;
        let mut current_style = TextStyle::default();
        let mut current_hyperlink: Option<String> = None;
        let mut current_image_alt: Option<String> = None;
        // The link the text being read is part of: the `w:hyperlink` around it (to an address,
        // or to a bookmark -- `None`), and the fields open around it (a `HYPERLINK` field's
        // result is a link too). `in_link` holds for a bookmark link as well, which is not kept
        // as a link but is still one.
        let mut link_element: Option<Option<String>> = None;
        let mut fields: Vec<WordField> = Vec::new();
        let mut in_link = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => match e.name().as_ref() {
                    // Skip mc:Fallback branches to avoid duplicating text box content
                    "mc:Fallback" => {
                        mc_fallback_depth += 1;
                    }
                    // Track w:txbxContent to suppress text capture (extracted separately)
                    "w:txbxContent" if mc_fallback_depth == 0 => {
                        txbx_content_depth += 1;
                    }
                    _ if mc_fallback_depth > 0 => {} // Skip everything inside mc:Fallback
                    _ if txbx_content_depth > 0 => {} // Skip everything inside w:txbxContent
                    "w:pPrChange" | "w:rPrChange" => replaced_depth += 1,
                    _ if replaced_depth > 0 => {}
                    "m:oMathPara" => math_para = Some(false),
                    "m:oMath" if !math.is_open() => {
                        // Equations of one display block stand on lines of their own.
                        if math_para == Some(true) {
                            if let Some(last) = para.runs.last_mut() {
                                last.line_break = true;
                            }
                        }
                        math.start(e);
                    }
                    _ if math.is_open() => math.start(e),
                    "w:pPr" => in_ppr = true,
                    "w:rPr" => in_rpr = true,
                    "w:r" => {
                        in_run = true;
                        current_style = run_base.clone();
                        if in_link {
                            current_style = current_style.in_link();
                        }
                    }
                    "w:t" | "w:delText" => in_text = true,
                    "w:instrText" => in_instr_text = true,
                    "w:fldSimple" => {
                        fields.push(WordField {
                            instruction: get_attr(e, "w:instr").unwrap_or_default(),
                            in_result: true,
                        });
                        (in_link, current_hyperlink) = link_state(&link_element, &fields);
                    }
                    "w:drawing" => {
                        in_drawing = true;
                        drawing_hidden = false;
                        current_image_alt = None;
                    }
                    "w:pict" | "w:object" => in_pict = true,
                    // A drawing or blip with children arrives as a start tag: a `wp:docPr`
                    // holding a hyperlink, an `a:blip` holding the extension list that names
                    // an SVG original or an effects layer. Read them like the empty forms.
                    "wp:docPr" if in_drawing => {
                        drawing_hidden = crate::drawing::is_hidden(e);
                        if let Some(alt) = drawing_description(e) {
                            current_image_alt = Some(alt);
                        }
                    }
                    "a:blip" if in_drawing => {
                        let hidden = current_style.hidden || drawing_hidden;
                        para.images
                            .extend(blip_image(e, &current_image_alt, hidden));
                    }
                    "w:ins" | "w:moveTo" => revisions.push(RevisionType::Inserted),
                    "w:del" | "w:moveFrom" => revisions.push(RevisionType::Deleted),
                    "w:hyperlink" => {
                        link_element = Some(
                            get_attr(e, "r:id")
                                .and_then(|id| self.relationships.get(&id))
                                .map(|rel| rel.target.clone()),
                        );
                        (in_link, current_hyperlink) = link_state(&link_element, &fields);
                    }
                    _ => {}
                },
                Ok(quick_xml::events::Event::Empty(ref e)) if math.is_open() => math.empty(e),
                Ok(quick_xml::events::Event::Empty(ref e)) => match e.name().as_ref() {
                    _ if mc_fallback_depth > 0 || txbx_content_depth > 0 => {} // Skip
                    _ if replaced_depth > 0 => {}
                    // A complex field: `begin`, its instruction, `separate`, its result, `end`.
                    "w:fldChar" => {
                        match get_attr(e, "w:fldCharType").as_deref() {
                            Some("begin") => fields.push(WordField {
                                instruction: String::new(),
                                in_result: false,
                            }),
                            Some("separate") => {
                                if let Some(field) = fields.last_mut() {
                                    field.in_result = true;
                                }
                            }
                            Some("end") => {
                                fields.pop();
                            }
                            _ => {}
                        }
                        (in_link, current_hyperlink) = link_state(&link_element, &fields);
                    }
                    "w:pStyle" if in_ppr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                let style_id = attr.value.as_ref();
                                para.style_id = Some(style_id.to_string());
                                para.heading = self.styles.get_heading_level(style_id);
                                run_base = paragraph_run_base(&self.styles, style_id);
                                // Also get style name from StyleMap
                                if let Some(style) = self.styles.styles.get(style_id) {
                                    if !style.name.is_empty() {
                                        para.style_name = Some(style.name.clone());
                                    }
                                }
                            }
                        }
                    }
                    "w:outlineLvl" if in_ppr => {
                        own_level = get_attr(e, "w:val").and_then(|val| val.parse().ok());
                    }
                    "w:jc" if in_ppr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                let val = attr.value.as_ref();
                                para.alignment = match val {
                                    "center" => TextAlignment::Center,
                                    "right" => TextAlignment::Right,
                                    "both" | "distribute" => TextAlignment::Justify,
                                    _ => TextAlignment::Left,
                                };
                            }
                        }
                    }
                    "w:rStyle" if in_rpr => {
                        if let Some(id) = get_attr(e, "w:val") {
                            apply_character_style(&self.styles, &id, &mut current_style);
                        }
                    }
                    "w:b" if in_rpr => {
                        let val = get_bool_attr(e, "w:val");
                        current_style.bold = val.unwrap_or(true);
                    }
                    "w:i" if in_rpr => {
                        let val = get_bool_attr(e, "w:val");
                        current_style.italic = val.unwrap_or(true);
                    }
                    "w:u" if in_rpr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                let val = attr.value.as_ref();
                                current_style.underline = val != "none";
                            }
                        }
                    }
                    "w:strike" if in_rpr => {
                        let val = get_bool_attr(e, "w:val");
                        current_style.strikethrough = val.unwrap_or(true);
                    }
                    "w:vanish" if in_rpr => {
                        let hidden = get_bool_attr(e, "w:val").unwrap_or(true);
                        if in_ppr {
                            mark_hidden = Some(hidden);
                        } else {
                            current_style.hidden = hidden;
                        }
                    }
                    "w:vertAlign" if in_rpr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                let val = attr.value.as_ref();
                                match val {
                                    "superscript" => current_style.superscript = true,
                                    "subscript" => current_style.subscript = true,
                                    _ => {}
                                }
                            }
                        }
                    }
                    "w:sz" if in_rpr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                let val = attr.value.as_ref();
                                current_style.size = val.parse().ok();
                            }
                        }
                    }
                    "w:color" if in_rpr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                let val = attr.value.as_ref();
                                if val != "auto" {
                                    current_style.color = Some(val.to_string());
                                }
                            }
                        }
                    }
                    "w:highlight" if in_rpr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:val" {
                                current_style.highlight = Some(attr.value.to_string());
                            }
                        }
                    }
                    "w:rFonts" if in_rpr => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:ascii" {
                                current_style.font = Some(attr.value.to_string());
                                break;
                            }
                        }
                    }
                    // Image handling: wp:docPr contains alt text
                    "wp:docPr" if in_drawing => {
                        drawing_hidden = crate::drawing::is_hidden(e);
                        if let Some(alt) = drawing_description(e) {
                            current_image_alt = Some(alt);
                        }
                    }
                    // Image handling: a:blip contains the image reference
                    "a:blip" if in_drawing => {
                        let hidden = current_style.hidden || drawing_hidden;
                        para.images
                            .extend(blip_image(e, &current_image_alt, hidden));
                    }
                    // VML image handling: v:imagedata references the image part
                    // A VML shape filled with a picture names the image in `v:fill`; a fill
                    // without `r:id` is a colour or gradient and shows no image.
                    "v:imagedata" | "v:fill" if in_pict => {
                        if let Some(mut image) = vml_inline_image(e) {
                            image.hidden = current_style.hidden;
                            para.images.push(image);
                        }
                    }
                    // Break handling - line break or page break
                    "w:br" if in_run => {
                        // Check for break type: page, column, or text wrapping (default)
                        let mut is_page_break = false;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:type" {
                                let break_type = attr.value.as_ref();
                                is_page_break = break_type == "page";
                            }
                        }

                        // Compute current revision type
                        let revision = current_revision(&revisions);

                        if is_page_break {
                            // Page break - mark run with page_break flag
                            if let Some(last_run) = run_to_break(&mut para, &current_style) {
                                last_run.page_break = true;
                            } else {
                                para.runs.push(TextRun {
                                    text: String::new(),
                                    style: current_style.clone(),
                                    hyperlink: None,
                                    line_break: false,
                                    page_break: true,
                                    revision,
                                    note: None,
                                });
                            }
                        } else {
                            // Line break (text wrapping or column break treated as line break)
                            if let Some(last_run) = run_to_break(&mut para, &current_style) {
                                last_run.line_break = true;
                            } else {
                                para.runs.push(TextRun {
                                    text: String::new(),
                                    style: current_style.clone(),
                                    hyperlink: None,
                                    line_break: true,
                                    page_break: false,
                                    revision,
                                    note: None,
                                });
                            }
                        }
                    }
                    // A character of a symbol font, named by its code in that font
                    "w:sym" if in_run => {
                        if let Some(symbol) = symbol_character(e) {
                            para.runs.push(TextRun {
                                text: symbol.to_string(),
                                style: current_style.clone(),
                                hyperlink: current_hyperlink.clone(),
                                line_break: false,
                                page_break: false,
                                revision: current_revision(&revisions),
                                note: None,
                            });
                        }
                    }
                    "w:del" | "w:moveFrom" if in_ppr && in_rpr => mark_removed = true,
                    // Tab character handling - convert <w:tab/> to tab character
                    "w:tab" if in_run => {
                        let revision = current_revision(&revisions);
                        para.runs.push(TextRun {
                            text: "\t".to_string(),
                            style: current_style.clone(),
                            hyperlink: current_hyperlink.clone(),
                            line_break: false,
                            page_break: false,
                            revision,
                            note: None,
                        });
                    }
                    // Carriage return handling - convert <w:cr/> to newline
                    "w:cr" if in_run => {
                        if let Some(last_run) = run_to_break(&mut para, &current_style) {
                            last_run.line_break = true;
                        } else {
                            let revision = current_revision(&revisions);
                            para.runs.push(TextRun {
                                text: String::new(),
                                style: current_style.clone(),
                                hyperlink: None,
                                line_break: true,
                                page_break: false,
                                revision,
                                note: None,
                            });
                        }
                    }
                    // Non-breaking hyphen handling
                    "w:noBreakHyphen" if in_run => {
                        let revision = current_revision(&revisions);
                        para.runs.push(TextRun {
                            text: "\u{2011}".to_string(), // Non-breaking hyphen Unicode
                            style: current_style.clone(),
                            hyperlink: current_hyperlink.clone(),
                            line_break: false,
                            page_break: false,
                            revision,
                            note: None,
                        });
                    }
                    // Soft hyphen handling (optional hyphen, usually invisible)
                    "w:softHyphen" if in_run => {
                        let revision = current_revision(&revisions);
                        para.runs.push(TextRun {
                            text: "\u{00AD}".to_string(), // Soft hyphen Unicode
                            style: current_style.clone(),
                            hyperlink: current_hyperlink.clone(),
                            line_break: false,
                            page_break: false,
                            revision,
                            note: None,
                        });
                    }
                    // Non-breaking space handling
                    "w:noBreakSpace" if in_run => {
                        let revision = current_revision(&revisions);
                        para.runs.push(TextRun {
                            text: "\u{00A0}".to_string(), // Non-breaking space Unicode
                            style: current_style.clone(),
                            hyperlink: current_hyperlink.clone(),
                            line_break: false,
                            page_break: false,
                            revision,
                            note: None,
                        });
                    }
                    // Footnote reference handling
                    "w:footnoteReference" if in_run => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:id" {
                                let id = attr.value.to_string();
                                // Only insert marker if this footnote has content
                                if self.footnotes.contains_key(&id) {
                                    para.runs.push(note_reference(id, &current_style));
                                }
                            }
                        }
                    }
                    // Comment reference handling: it stands where the commented text ends
                    "w:commentReference" if in_run => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:id" {
                                let id = attr.value.to_string();
                                // Only insert marker if this comment has content
                                if self.comments.contains_key(&id) {
                                    para.runs
                                        .push(note_reference(format!("c{id}"), &current_style));
                                }
                            }
                        }
                    }
                    // Endnote reference handling
                    "w:endnoteReference" if in_run => {
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == "w:id" {
                                let id = attr.value.to_string();
                                // Only insert marker if this endnote has content
                                if self.endnotes.contains_key(&id) {
                                    para.runs
                                        .push(note_reference(format!("e{id}"), &current_style));
                                }
                            }
                        }
                    }
                    _ => {}
                },
                Ok(quick_xml::events::Event::Text(ref e)) if math.is_open() => {
                    math.text(&crate::decode::decode_text_lossy(e));
                }
                Ok(quick_xml::events::Event::GeneralRef(ref e)) if math.is_open() => {
                    math.text(&crate::decode::resolve_general_ref(e));
                }
                // A field's instruction: read, never shown.
                Ok(quick_xml::events::Event::Text(ref e))
                    if in_instr_text && mc_fallback_depth == 0 && txbx_content_depth == 0 =>
                {
                    if let Some(field) = fields.last_mut().filter(|f| !f.in_result) {
                        field
                            .instruction
                            .push_str(&crate::decode::decode_text_lossy(e));
                    }
                }
                Ok(quick_xml::events::Event::Text(ref e))
                    if in_run
                        && in_text
                        && !in_instr_text
                        && mc_fallback_depth == 0
                        && txbx_content_depth == 0 =>
                {
                    // Only extract text from w:t elements, skip w:instrText (field codes)
                    // Also skip text inside mc:Fallback and w:txbxContent (extracted separately)
                    let text = crate::decode::decode_text_lossy(e);
                    if !text.is_empty() {
                        let revision = current_revision(&revisions);
                        let run = TextRun {
                            text,
                            style: current_style.clone(),
                            hyperlink: current_hyperlink.clone(),
                            line_break: false,
                            page_break: false,
                            revision,
                            note: None,
                        };
                        para.runs.push(run);
                    }
                }
                // quick-xml 0.40+ delivers entity refs separately; mirror the Text
                // arm so a run like "AT&amp;T" keeps its ampersand. The entity
                // becomes its own run, which concatenates identically on render.
                Ok(quick_xml::events::Event::GeneralRef(ref e))
                    if in_run
                        && in_text
                        && !in_instr_text
                        && mc_fallback_depth == 0
                        && txbx_content_depth == 0 =>
                {
                    let text = crate::decode::resolve_general_ref(e);
                    if !text.is_empty() {
                        let revision = current_revision(&revisions);
                        let run = TextRun {
                            text,
                            style: current_style.clone(),
                            hyperlink: current_hyperlink.clone(),
                            line_break: false,
                            page_break: false,
                            revision,
                            note: None,
                        };
                        para.runs.push(run);
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => match e.name().as_ref() {
                    "mc:Fallback" if mc_fallback_depth > 0 => {
                        mc_fallback_depth -= 1;
                    }
                    "w:txbxContent" if txbx_content_depth > 0 => {
                        txbx_content_depth -= 1;
                    }
                    _ if mc_fallback_depth > 0 || txbx_content_depth > 0 => {} // Skip
                    "w:pPrChange" | "w:rPrChange" => {
                        replaced_depth = replaced_depth.saturating_sub(1);
                    }
                    _ if replaced_depth > 0 => {}
                    _ if math.is_open() => {
                        if let Some(text) = math.end().filter(|text| !text.is_empty()) {
                            para.runs.push(TextRun {
                                text,
                                style: run_base.clone(),
                                hyperlink: current_hyperlink.clone(),
                                line_break: false,
                                page_break: false,
                                revision: current_revision(&revisions),
                                note: None,
                            });
                            math_para = math_para.map(|_| true);
                        }
                    }
                    "m:oMathPara" => math_para = None,
                    "w:pPr" => in_ppr = false,
                    "w:rPr" => {
                        in_rpr = false;
                        // After the run's own properties, so an underline they set is the
                        // link's look too.
                        if in_run && in_link {
                            current_style = std::mem::take(&mut current_style).in_link();
                        }
                    }
                    "w:r" => in_run = false,
                    "w:t" | "w:delText" => in_text = false,
                    "w:instrText" => in_instr_text = false,
                    "w:hyperlink" => {
                        link_element = None;
                        (in_link, current_hyperlink) = link_state(&link_element, &fields);
                    }
                    "w:fldSimple" => {
                        fields.pop();
                        (in_link, current_hyperlink) = link_state(&link_element, &fields);
                    }
                    "w:drawing" => {
                        in_drawing = false;
                        current_image_alt = None;
                    }
                    "w:pict" | "w:object" => in_pict = false,
                    "w:ins" | "w:moveTo" | "w:del" | "w:moveFrom" => {
                        revisions.pop();
                    }
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(Error::xml_parse_with_context(e.to_string(), "paragraph")),
                _ => {}
            }
            buf.clear();
        }

        // A level the paragraph sets itself puts it in the outline as a style's does
        // (ECMA-376 Part 1, 17.3.1.20): 0 to 8 are its levels, 9 is body text.
        if let Some(level) = own_level {
            para.heading = crate::model::HeadingLevel::from_number(level.saturating_add(1));
        }

        // Parse numbering (list info)
        // A paragraph taken out or hidden whole, mark and all, is no item: it neither has a
        // number nor uses one up.
        let removed = (mark_removed || mark_hidden.unwrap_or(run_base.hidden))
            && para
                .runs
                .iter()
                .all(|run| run.revision == RevisionType::Deleted || run.style.hidden);
        if !removed {
            let style_id = para.style_id.clone();
            para.list_info = self.parse_list_info(xml, style_id.as_deref());
        }
        para.code_block = is_code_paragraph(&self.styles, &para);

        Ok(para)
    }

    /// Extract paragraphs from `w:txbxContent` elements (text boxes/shapes).
    ///
    /// Text boxes in DOCX appear inside `w:drawing` or `mc:AlternateContent` elements.
    /// This method finds all `w:txbxContent` sections (skipping those inside `mc:Fallback`
    /// to avoid duplication) and parses the inner `<w:p>` elements as regular paragraphs.
    ///
    /// The text of a diagram comes the same way: neither is in the line of the paragraph it is
    /// anchored in.
    fn extract_textbox_paragraphs(&mut self, xml: &str) -> Vec<Paragraph> {
        let mut paragraphs = Vec::new();
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(false);

        let mut buf = Vec::new();
        let mut mc_fallback_depth: u32 = 0;
        let mut txbx_content_depth: u32 = 0;
        let mut in_txbx_para = false;
        let mut txbx_para_xml = String::new();
        let mut txbx_para_depth: u32 = 0; // Track nested elements inside the text box <w:p>
                                          // Whether the run the text box is anchored in is hidden, and the box with it.
        let mut run_hidden = HiddenRun::new(&self.styles);
        let mut anchor_hidden = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    let name = e.name();
                    match name.as_ref() {
                        "mc:Fallback" => {
                            mc_fallback_depth += 1;
                        }
                        "w:txbxContent" if mc_fallback_depth == 0 => {
                            if txbx_content_depth == 0 {
                                anchor_hidden = run_hidden.is_hidden();
                            }
                            txbx_content_depth += 1;
                        }
                        _ if txbx_content_depth == 0 && mc_fallback_depth == 0 => {
                            run_hidden.start(name.as_ref());
                            run_hidden.property(&self.styles, e);
                            paragraphs.extend(self.diagram_items(e, run_hidden.is_hidden()));
                        }
                        "w:p" if txbx_content_depth > 0 && !in_txbx_para => {
                            in_txbx_para = true;
                            txbx_para_depth = 0;
                            txbx_para_xml.clear();
                            txbx_para_xml.push_str("<w:p");
                            for attr in e.attributes().flatten() {
                                txbx_para_xml.push_str(&format!(
                                    " {}=\"{}\"",
                                    attr.key.as_ref(),
                                    attr.value.as_ref()
                                ));
                            }
                            txbx_para_xml.push('>');
                        }
                        _ if in_txbx_para => {
                            txbx_para_depth += 1;
                            txbx_para_xml.push('<');
                            txbx_para_xml.push_str(name.as_ref());
                            for attr in e.attributes().flatten() {
                                txbx_para_xml.push_str(&format!(
                                    " {}=\"{}\"",
                                    attr.key.as_ref(),
                                    attr.value.as_ref()
                                ));
                            }
                            txbx_para_xml.push('>');
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e))
                    if txbx_content_depth == 0 && mc_fallback_depth == 0 =>
                {
                    run_hidden.property(&self.styles, e);
                    paragraphs.extend(self.diagram_items(e, run_hidden.is_hidden()));
                }
                Ok(quick_xml::events::Event::Empty(ref e)) if in_txbx_para => {
                    paragraphs.extend(self.diagram_items(e, anchor_hidden));
                    let name = e.name();
                    txbx_para_xml.push('<');
                    txbx_para_xml.push_str(name.as_ref());
                    for attr in e.attributes().flatten() {
                        txbx_para_xml.push_str(&format!(
                            " {}=\"{}\"",
                            attr.key.as_ref(),
                            attr.value.as_ref()
                        ));
                    }
                    txbx_para_xml.push_str("/>");
                }
                Ok(quick_xml::events::Event::Text(ref e)) if in_txbx_para => {
                    let text = crate::decode::decode_text_lossy(e);
                    txbx_para_xml.push_str(&escape_xml(&text));
                }
                // Re-serialized buffer (parsed a second time): re-emit the resolved
                // entity through escape_xml so the second pass decodes it again.
                Ok(quick_xml::events::Event::GeneralRef(ref e)) if in_txbx_para => {
                    let decoded = crate::decode::resolve_general_ref(e);
                    txbx_para_xml.push_str(&escape_xml(&decoded));
                }
                Ok(quick_xml::events::Event::End(ref e)) => {
                    let name = e.name();
                    match name.as_ref() {
                        "mc:Fallback" if mc_fallback_depth > 0 => {
                            mc_fallback_depth -= 1;
                        }
                        "w:txbxContent" if txbx_content_depth > 0 => {
                            txbx_content_depth -= 1;
                        }
                        _ if txbx_content_depth == 0 && mc_fallback_depth == 0 => {
                            run_hidden.end(name.as_ref());
                        }
                        "w:p" if in_txbx_para && txbx_para_depth == 0 => {
                            txbx_para_xml.push_str("</w:p>");
                            if let Ok(mut para) = self.parse_paragraph(&txbx_para_xml) {
                                if anchor_hidden {
                                    para.runs.iter_mut().for_each(|run| run.style.hidden = true);
                                    para.images.iter_mut().for_each(|image| image.hidden = true);
                                }
                                if !para.text_with_hidden().is_empty() {
                                    paragraphs.push(para);
                                }
                            }
                            in_txbx_para = false;
                        }
                        _ if in_txbx_para => {
                            txbx_para_depth = txbx_para_depth.saturating_sub(1);
                            txbx_para_xml.push_str("</");
                            txbx_para_xml.push_str(name.as_ref());
                            txbx_para_xml.push('>');
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }

        paragraphs
    }

    /// The text of the diagram `e` names, when it is a `dgm:relIds`, as the items of a list.
    fn diagram_items(&mut self, e: &quick_xml::events::BytesStart, hidden: bool) -> Vec<Paragraph> {
        let Some(id) = crate::diagrams::data_relationship(e) else {
            return Vec::new();
        };
        let part = self
            .relationships
            .get(&id)
            .filter(|rel| !rel.external && rel.rel_type.ends_with("/diagramData"))
            .map(|rel| OoxmlContainer::resolve_path("word/document.xml", &rel.target));
        let Some(mut items) = crate::diagrams::read_diagram(&self.container, part.as_deref())
        else {
            self.unread_diagrams += usize::from(!hidden);
            return Vec::new();
        };
        if hidden {
            let runs = items.iter_mut().flat_map(|item| &mut item.runs);
            runs.for_each(|run| run.style.hidden = true);
        }
        items
    }

    /// The list a paragraph is an item of, and its number there: by its own numbering
    /// properties, and for those it leaves out by its style's (17.3.1.19).
    fn parse_list_info(&mut self, xml: &str, style_id: Option<&str>) -> Option<ListInfo> {
        let own = own_numbering(xml);
        let style_id = style_id.or(self.styles.default_paragraph.as_deref());
        let styles: Vec<_> = style_id
            .map(|id| self.styles.chain(id).collect())
            .unwrap_or_default();

        let (num_id, by_style) = match own.num_id {
            Some(num_id) => (num_id, false),
            None => (styles.iter().find_map(|s| s.num_id.clone())?, true),
        };
        let level = own.level.or_else(|| {
            // A style's paragraphs are at the level tied to the style (`w:pStyle`), whatever
            // level its own properties state (17.9.23).
            let tied = |s: &&Style| self.numbering.level_of_style(&num_id, &s.id);
            by_style
                .then(|| {
                    let tied = styles.iter().find_map(tied);
                    tied.or_else(|| styles.iter().find_map(|s| s.num_level))
                })
                .flatten()
        });
        let level = level.unwrap_or(0);

        let item = self.numbering.next_item(&num_id, level)?;
        Some(ListInfo {
            list_type: item.list_type,
            level,
            number: (item.list_type == ListType::Numbered).then_some(item.number),
            marker_text: item.marker_text,
            marker_image: None,
        })
    }

    /// Parse a table element.
    /// Parse a table: its rows and cells, each cell's paragraphs read by [`Self::parse_paragraph`]
    /// -- the same reading the body's paragraphs get, links, tracked changes, notes and all -- and
    /// its nested tables recursively.
    fn parse_table(&mut self, xml: &str) -> Result<Table> {
        let mut reader = crate::decode::reader_for(xml);
        // Don't trim text - preserve whitespace from xml:space="preserve" elements
        reader.config_mut().trim_text(false);
        self.read_table(&mut reader, 0)
    }

    /// Reads the table `reader` is in, `depth` tables deep, up to its end tag. A table nested in
    /// one of its cells is read where it stands, so however deep the nesting, the XML is read
    /// once; one nested deeper than [`MAX_TABLE_NESTING`] is passed over.
    fn read_table(&mut self, reader: &mut quick_xml::Reader<&[u8]>, depth: u32) -> Result<Table> {
        let mut table = Table::new();
        let mut buf = Vec::new();
        let mut in_row = false;
        let mut in_cell = false;
        let mut current_row: Option<Row> = None;
        let mut cell_paragraphs: Vec<Paragraph> = Vec::new();
        let mut cell_nested_tables: Vec<Table> = Vec::new();
        let mut is_header_row = false;
        let mut col_span = 1u32;
        let mut row_span = 1u32;
        let mut cell_alignment = CellAlignment::Left;
        let mut in_tc_pr = false; // Track w:tcPr (table cell properties)

        // A cell paragraph's XML, collected whole and handed to the paragraph parser.
        let mut paragraph_xml = String::new();
        let mut in_paragraph = false;
        let mut para_depth: u32 = 0; // Nested w:p depth (text boxes)

        // vMerge rowspan tracking: col_cursor tracks logical column position within current row;
        // vmerge_origins maps logical_col -> (row_idx, cell_idx) of the origin cell.
        let mut col_cursor = 0usize;
        let mut vmerge_origins: HashMap<usize, (usize, usize)> = HashMap::new();

        // The table elements open: this one, and any written outside a cell, whose rows are taken
        // as this one's. A nested table's own start tag has been read already.
        let mut open_tables = u32::from(depth > 0);

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    let name = e.name();

                    if in_paragraph {
                        if name.as_ref() == "w:p" {
                            para_depth += 1;
                        }
                        push_start_tag(&mut paragraph_xml, e);
                        continue;
                    }

                    match name.as_ref() {
                        "w:tbl" if in_cell => {
                            if depth < MAX_TABLE_NESTING {
                                cell_nested_tables.push(self.read_table(reader, depth + 1)?);
                            } else {
                                let end = e.to_end().into_owned();
                                reader.read_to_end_into(end.name(), &mut Vec::new())?;
                            }
                        }
                        "w:tbl" => open_tables += 1,
                        "w:tr" => {
                            in_row = true;
                            current_row = Some(Row {
                                cells: Vec::new(),
                                is_header: false,
                                ..Default::default()
                            });
                            is_header_row = false;
                        }
                        "w:tc" => {
                            in_cell = true;
                            cell_paragraphs.clear();
                            cell_nested_tables.clear();
                            col_span = 1;
                            row_span = 1;
                            cell_alignment = CellAlignment::Left;
                        }
                        "w:tcPr" if in_cell => {
                            in_tc_pr = true;
                        }
                        "w:p" if in_cell => {
                            in_paragraph = true;
                            para_depth = 0;
                            paragraph_xml.clear();
                            push_start_tag(&mut paragraph_xml, e);
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e)) => {
                    let name = e.name();

                    if in_paragraph {
                        push_empty_tag(&mut paragraph_xml, e);
                        continue;
                    }

                    match name.as_ref() {
                        "w:tblHeader" if in_row => {
                            is_header_row = true;
                        }
                        "w:gridSpan" if in_cell => {
                            if let Some(val) = get_attr(e, "w:val") {
                                col_span = val.parse().unwrap_or(1);
                            }
                        }
                        "w:vMerge" if in_cell => {
                            if get_attr(e, "w:val").is_none() {
                                row_span = 0;
                            }
                        }
                        "w:jc" if in_tc_pr => {
                            if let Some(val) = get_attr(e, "w:val") {
                                cell_alignment = match val.as_str() {
                                    "center" => CellAlignment::Center,
                                    "right" | "end" => CellAlignment::Right,
                                    _ => CellAlignment::Left,
                                };
                            }
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Text(ref e)) => {
                    let text = escape_xml(&crate::decode::decode_text_lossy(e));
                    if in_paragraph {
                        paragraph_xml.push_str(&text);
                    }
                }
                // quick-xml 0.40+ delivers entity refs separately: re-emit them resolved, and the
                // re-parse of the collected XML decodes them again.
                Ok(quick_xml::events::Event::GeneralRef(ref e)) => {
                    let text = escape_xml(&crate::decode::resolve_general_ref(e));
                    if in_paragraph {
                        paragraph_xml.push_str(&text);
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => {
                    let name = e.name();

                    if in_paragraph {
                        if name.as_ref() == "w:p" && para_depth == 0 {
                            paragraph_xml.push_str("</w:p>");
                            in_paragraph = false;
                            // Text boxes are pulled out first, as paragraphs of their own.
                            let textbox_paras = self.extract_textbox_paragraphs(&paragraph_xml);
                            if let Ok(mut para) = self.parse_paragraph(&paragraph_xml) {
                                // A cell's paragraphs are its content, not the document's
                                // outline: a heading style does not make a heading in a cell.
                                para.heading = crate::model::HeadingLevel::None;
                                if !para.is_empty() {
                                    cell_paragraphs.push(para);
                                }
                            }
                            cell_paragraphs.extend(textbox_paras);
                        } else {
                            if name.as_ref() == "w:p" {
                                para_depth = para_depth.saturating_sub(1);
                            }
                            push_end_tag(&mut paragraph_xml, name.as_ref());
                        }
                        continue;
                    }

                    match name.as_ref() {
                        "w:tbl" => {
                            open_tables = open_tables.saturating_sub(1);
                            if open_tables == 0 {
                                break;
                            }
                        }
                        "w:tr" => {
                            if let Some(mut row) = current_row.take() {
                                row.is_header = is_header_row;
                                table.add_row(row);
                            }
                            in_row = false;
                            col_cursor = 0;
                        }
                        "w:tcPr" => {
                            in_tc_pr = false;
                        }
                        "w:tc" => {
                            if row_span > 0 {
                                // Use collected paragraphs, or empty paragraph if none
                                let content = if cell_paragraphs.is_empty() {
                                    vec![Paragraph::new()]
                                } else {
                                    std::mem::take(&mut cell_paragraphs)
                                };
                                let cell = Cell {
                                    content,
                                    nested_tables: std::mem::take(&mut cell_nested_tables),
                                    col_span,
                                    row_span,
                                    alignment: cell_alignment,
                                    vertical_alignment: VerticalAlignment::default(),
                                    is_header: is_header_row,
                                    background: None,
                                    background_image: None,
                                    ..Default::default()
                                };
                                // Track as vMerge origin: row_idx = table.rows.len() (index
                                // the current row will have once pushed in </w:tr> handler)
                                if let Some(ref row) = current_row {
                                    vmerge_origins
                                        .insert(col_cursor, (table.rows.len(), row.cells.len()));
                                }
                                if let Some(ref mut row) = current_row {
                                    row.cells.push(cell);
                                }
                            } else {
                                // Continuation cell: find origin and increment its row_span
                                if let Some(&(origin_row_idx, origin_cell_idx)) =
                                    vmerge_origins.get(&col_cursor)
                                {
                                    if let Some(row) = table.rows.get_mut(origin_row_idx) {
                                        if let Some(cell) = row.cells.get_mut(origin_cell_idx) {
                                            cell.row_span += 1;
                                        }
                                    }
                                }
                                cell_paragraphs.clear();
                                cell_nested_tables.clear();
                            }
                            col_cursor += col_span as usize;
                            in_cell = false;
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(Error::xml_parse_with_context(e.to_string(), "table")),
                _ => {}
            }
            buf.clear();
        }

        Ok(table)
    }

    /// Extract embedded resources (images, etc.).
    ///
    /// Every image relationship of the main document part is listed, keyed by its
    /// relationship id, and annotated with what the document's pictures say about it: a
    /// picture's SVG original or HD Photo layer is a companion of the image it shows, not a
    /// picture of its own (see [`crate::drawing`]).
    fn extract_resources(&self, doc: &mut Document) -> Result<()> {
        const PART: &str = "word/document.xml";
        let pictures = self
            .container
            .read_xml_optional(PART)?
            .map(|xml| crate::drawing::scan_pictures(&xml))
            .unwrap_or_default();

        for (id, rel) in &self.relationships.by_id {
            let is_image = rel.rel_type.contains("/image") || rel.rel_type.ends_with("/hdphoto");
            if !is_image || rel.external {
                continue;
            }
            let path = OoxmlContainer::resolve_path(PART, &rel.target);
            let Ok(data) = self.container.read_binary(&path) else {
                continue;
            };
            let mut resource = Resource::from_part(&path, data);
            if let Some((role, primary)) = pictures.companions.get(id) {
                resource.role = *role;
                resource.companion_of = Some(primary.clone());
            } else {
                resource.alt_text = pictures.alt_texts.get(id).cloned();
            }
            doc.resources.insert(id.clone(), resource);
        }

        Ok(())
    }

    /// Get a reference to the container.
    pub fn container(&self) -> &OoxmlContainer {
        &self.container
    }
}

/// A field open in a paragraph: its instruction, and whether its result is being read.
struct WordField {
    instruction: String,
    in_result: bool,
}

/// Whether the text being read is part of a link, and the address it is kept with: the
/// `w:hyperlink` around it -- to an address, or to a bookmark (`None`: a link, not kept as one) --
/// or else a `HYPERLINK` field whose result it is.
fn link_state(element: &Option<Option<String>>, fields: &[WordField]) -> (bool, Option<String>) {
    if let Some(target) = element {
        return (true, target.clone());
    }
    match fields
        .iter()
        .rev()
        .filter(|f| f.in_result)
        .find_map(|f| crate::fields::hyperlink_target(&f.instruction))
    {
        Some(crate::fields::LinkTarget::Address(address)) => (true, Some(address)),
        Some(crate::fields::LinkTarget::Bookmark(_)) => (true, None),
        None => (false, None),
    }
}

/// How deep tables may nest inside table cells. A table is read by reading its nested tables the
/// same way, so the depth a file asks for is the depth of the call stack (and of every later walk
/// over the result): a file that nests thousands of tables overflows the stack. Documents nest a
/// few (the deepest of 130 public sample documents nests four); a table deeper than this is not
/// read.
const MAX_TABLE_NESTING: u32 = 64;

/// Character styles that set text as code: pandoc writes `VerbatimChar`, Word names its
/// built-in ones `HTML Code`, `HTML Keyboard`, `HTML Sample` and `HTML Typewriter`.
const CODE_CHARACTER_STYLES: &[&str] = &[
    "VerbatimChar",
    "HTMLCode",
    "HTMLKeyboard",
    "HTMLSample",
    "HTMLTypewriter",
];

/// Paragraph styles that mark code, by name or id compared without case or punctuation:
/// `Source Code` (what pandoc writes, and reads back as a code block), Word's built-in
/// `HTML Preformatted`, and a style a writer called `Code`.
const CODE_PARAGRAPH_STYLES: &[&str] = &["sourcecode", "htmlpreformatted", "code"];

/// Faces that set every character at one width.
const MONOSPACED_FACES: &[&str] = &[
    "andale mono",
    "cascadia code",
    "cascadia mono",
    "consolas",
    "courier",
    "courier new",
    "d2coding",
    "dejavu sans mono",
    "fira code",
    "fira mono",
    "ibm plex mono",
    "inconsolata",
    "jetbrains mono",
    "liberation mono",
    "lucida console",
    "lucida sans typewriter",
    "menlo",
    "monaco",
    "roboto mono",
    "source code pro",
    "ubuntu mono",
];

/// The numbering properties a paragraph states itself (`w:pPr`/`w:numPr`).
#[derive(Default)]
struct OwnNumbering {
    num_id: Option<String>,
    level: Option<u8>,
}

/// Read the numbering properties of the paragraph `xml` opens with: not those it had before a
/// tracked change (`w:pPrChange`), nor those of the paragraphs of a text box in it.
fn own_numbering(xml: &str) -> OwnNumbering {
    use quick_xml::events::Event;

    let mut own = OwnNumbering::default();
    let mut reader = crate::decode::reader_for(xml);
    let mut buf = Vec::new();
    let mut in_ppr = false;
    let mut in_change = false;
    loop {
        let event = reader.read_event_into(&mut buf);
        let empty = matches!(event, Ok(Event::Empty(_)));
        match event {
            Ok(Event::Start(ref e) | Event::Empty(ref e)) => {
                let value = || {
                    e.attributes()
                        .flatten()
                        .find(|a| a.key.as_ref() == "w:val")
                        .map(|a| crate::decode::attr_value(&a))
                };
                match e.name().as_ref() {
                    "w:p" => {}
                    "w:pPr" if !in_ppr && !empty => in_ppr = true,
                    // The properties come first: a paragraph that opens with anything else
                    // has none.
                    _ if !in_ppr => break,
                    "w:pPrChange" => in_change = !empty,
                    "w:numId" if !in_change => own.num_id = value(),
                    "w:ilvl" if !in_change => own.level = value().and_then(|v| v.parse().ok()),
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => match e.name().as_ref() {
                "w:pPrChange" => in_change = false,
                "w:pPr" if !in_change => break,
                _ => {}
            },
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    own
}

/// The code style a paragraph style is, or is based on.
fn code_paragraph_style(styles: &StyleMap, id: &str) -> Option<&'static str> {
    let squash = |s: &str| -> String {
        s.chars()
            .filter(|c| c.is_alphanumeric())
            .flat_map(char::to_lowercase)
            .collect()
    };
    let mut chain = Some(id);
    for _ in 0..=10 {
        let current = chain?;
        let style = styles.styles.get(current);
        let names = [Some(squash(current)), style.map(|s| squash(&s.name))];
        if let Some(found) = CODE_PARAGRAPH_STYLES
            .iter()
            .find(|code| names.iter().flatten().any(|name| name == *code))
        {
            return Some(found);
        }
        chain = style.and_then(|s| s.based_on.as_deref());
    }
    None
}

/// Whether a paragraph is a line of code. The style has to say so and the text must not
/// contradict it: writers keep `HTML Preformatted` on prose pasted from a web page and set it
/// in a proportional face. `Source Code` may leave the face to the reader; the other two name
/// styles whose text is code only when a monospaced face shows it.
///
/// A heading, a list item, a paragraph with a picture or a note reference stays what it is:
/// a fenced block could not hold any of them.
fn is_code_paragraph(styles: &StyleMap, para: &Paragraph) -> bool {
    let Some(style) = para
        .style_id
        .as_deref()
        .and_then(|id| code_paragraph_style(styles, id))
    else {
        return false;
    };
    can_be_fenced(para)
        && text_runs(para).all(|run| match run.style.font.as_deref() {
            _ if run.style.code => true,
            Some(face) => is_monospaced(face),
            None => style == "sourcecode",
        })
}

/// Whether a fenced block can hold the paragraph: it is text only, and no heading or list item.
fn can_be_fenced(para: &Paragraph) -> bool {
    !para.heading.is_heading()
        && para.list_info.is_none()
        && para.images.is_empty()
        && para.runs.iter().all(|run| run.note.is_none())
}

/// The runs of a paragraph that show something.
fn text_runs(para: &Paragraph) -> impl Iterator<Item = &TextRun> {
    para.runs.iter().filter(|run| !run.text.trim().is_empty())
}

fn is_monospaced(face: &str) -> bool {
    MONOSPACED_FACES
        .iter()
        .any(|mono| face.eq_ignore_ascii_case(mono))
}

/// Take the lines around a code paragraph that belong to the same listing. A listing typed in a
/// monospaced face keeps the code style on some of its lines only, and those would be fenced
/// apart from the rest. A line next to a code paragraph, set in a monospaced face throughout, is
/// a line of that listing, and so on from that line; so are the empty paragraphs between two of
/// them. A monospaced face alone does not make code: the listing has to hold a line whose style
/// says so, and `body_face`, the face the document's plain text is set in, says nothing.
fn extend_code_listings(blocks: &mut [Block], body_face: Option<&str>) {
    let is_blank = |block: &Block| match block {
        Block::Paragraph(p) => can_be_fenced(p) && text_runs(p).next().is_none(),
        _ => false,
    };
    let is_line = |block: &Block| match block {
        Block::Paragraph(p) => {
            can_be_fenced(p)
                && text_runs(p).next().is_some()
                && (p.code_block
                    || text_runs(p).all(|run| {
                        run.style.font.as_deref().is_some_and(|face| {
                            is_monospaced(face)
                                && !body_face.is_some_and(|body| face.eq_ignore_ascii_case(body))
                        })
                    }))
        }
        _ => false,
    };
    let mut start = 0;
    while start < blocks.len() {
        if !is_line(&blocks[start]) {
            start += 1;
            continue;
        }
        // The lines from `start`, up to the last one only blank paragraphs separate from it.
        let mut end = start + 1;
        for (i, block) in blocks.iter().enumerate().skip(end) {
            if is_line(block) {
                end = i + 1;
            } else if !is_blank(block) {
                break;
            }
        }
        let styled = |block: &Block| matches!(block, Block::Paragraph(p) if p.code_block && text_runs(p).next().is_some());
        if blocks[start..end].iter().any(styled) {
            for block in &mut blocks[start..end] {
                if let Block::Paragraph(para) = block {
                    para.code_block = true;
                }
            }
        }
        start = end;
    }
}

/// Apply the character style a run names (`w:rStyle`) to its style: the style's run
/// properties, inheritance resolved, as the base the run's own properties then override —
/// `w:rStyle` is the first child of `w:rPr`. A code character style also marks the run as code.
///
/// Bold, italic, strikethrough and hidden are toggle properties (ECMA-376 Part 1, 17.7.3): set
/// by the paragraph's style and the character style both, they are off -- emphasis stands out
/// from an italic quotation by being upright.
fn apply_character_style(styles: &StyleMap, id: &str, style: &mut TextStyle) {
    let Some(resolved) = styles.get_resolved(id) else {
        return;
    };
    let by_paragraph = style.clone();
    let props = &resolved.run_props;
    apply_run_props(props, style);
    style.bold = by_paragraph.bold ^ props.bold.unwrap_or(false);
    style.italic = by_paragraph.italic ^ props.italic.unwrap_or(false);
    style.strikethrough = by_paragraph.strikethrough ^ props.strike.unwrap_or(false);
    style.hidden = by_paragraph.hidden ^ props.hidden.unwrap_or(false);
    let mut chain = Some(id.to_string());
    let mut depth = 0;
    while let (Some(current), true) = (chain, depth <= 10) {
        if CODE_CHARACTER_STYLES.contains(&current.as_str()) {
            style.code = true;
            break;
        }
        chain = styles.styles.get(&current).and_then(|s| s.based_on.clone());
        depth += 1;
    }
}

/// The formatting every run of a paragraph starts from: the run properties of the paragraph's
/// style (`w:pStyle`), inheritance resolved. A run's character style and its own properties
/// are applied over it — the order Word resolves them in.
fn paragraph_run_base(styles: &StyleMap, id: &str) -> TextStyle {
    let mut style = TextStyle::default();
    if let Some(resolved) = styles.get_resolved(id) {
        apply_run_props(&resolved.run_props, &mut style);
    }
    style
}

/// Set every property `props` states on `style`, leaving the rest as they are.
fn apply_run_props(props: &crate::docx::styles::RunProps, style: &mut TextStyle) {
    if let Some(bold) = props.bold {
        style.bold = bold;
    }
    if let Some(italic) = props.italic {
        style.italic = italic;
    }
    if let Some(underline) = props.underline {
        style.underline = underline;
    }
    if let Some(strike) = props.strike {
        style.strikethrough = strike;
    }
    if props.font_name.is_some() {
        style.font = props.font_name.clone();
    }
    if props.font_size.is_some() {
        style.size = props.font_size;
    }
    if props.color.is_some() {
        style.color = props.color.clone();
    }
    if props.highlight.is_some() {
        style.highlight = props.highlight.clone();
    }
    if let Some(hidden) = props.hidden {
        style.hidden = hidden;
    }
}

/// Whether the text of a paragraph in the style `id` -- the document's default one where it
/// names none -- is hidden text.
fn hidden_by_style(styles: &StyleMap, id: Option<&str>) -> bool {
    id.or(styles.default_paragraph.as_deref())
        .and_then(|id| styles.get_resolved(id))
        .and_then(|style| style.run_props.hidden)
        .unwrap_or(false)
}

/// The run a break ends: the one before it, unless only one of the two is hidden.
fn run_to_break<'a>(para: &'a mut Paragraph, style: &TextStyle) -> Option<&'a mut TextRun> {
    para.runs
        .last_mut()
        .filter(|last| last.style.hidden == style.hidden)
}

/// A reference to the note `label`, hidden when it stands in hidden text.
fn note_reference(label: String, style: &TextStyle) -> TextRun {
    let mut run = TextRun::note_reference(label);
    run.style.hidden = style.hidden;
    run
}

/// Follows a paragraph's elements to say whether the run being read is hidden, for the readers
/// that do not build the run's whole style.
struct HiddenRun {
    by_default: bool,
    paragraph: bool,
    run: bool,
    in_ppr: bool,
    in_rpr: bool,
    /// Inside a drawing that is not displayed.
    drawing: bool,
    /// Inside the formatting a tracked change replaced.
    replaced_depth: u32,
}

impl HiddenRun {
    fn new(styles: &StyleMap) -> Self {
        let by_default = hidden_by_style(styles, None);
        Self {
            by_default,
            paragraph: by_default,
            run: by_default,
            in_ppr: false,
            in_rpr: false,
            drawing: false,
            replaced_depth: 0,
        }
    }

    fn is_hidden(&self) -> bool {
        self.run || self.drawing
    }

    fn start(&mut self, name: &str) {
        match name {
            "w:pPrChange" | "w:rPrChange" => self.replaced_depth += 1,
            _ if self.replaced_depth > 0 => {}
            "w:p" => self.paragraph = self.by_default,
            "w:r" => self.run = self.paragraph,
            "w:pPr" => self.in_ppr = true,
            "w:rPr" => self.in_rpr = true,
            _ => {}
        }
    }

    fn property(&mut self, styles: &StyleMap, e: &quick_xml::events::BytesStart) {
        if self.replaced_depth > 0 {
            return;
        }
        match e.name().as_ref() {
            "w:pStyle" if self.in_ppr => {
                self.paragraph = hidden_by_style(styles, get_attr(e, "w:val").as_deref());
            }
            "w:rStyle" if self.in_rpr && !self.in_ppr => {
                if let Some(hidden) = get_attr(e, "w:val")
                    .and_then(|id| styles.get_resolved(&id))
                    .and_then(|style| style.run_props.hidden)
                {
                    self.run = self.paragraph ^ hidden;
                }
            }
            "w:vanish" if self.in_rpr && !self.in_ppr => {
                self.run = get_bool_attr(e, "w:val").unwrap_or(true);
            }
            "wp:docPr" => self.drawing = crate::drawing::is_hidden(e),
            _ => {}
        }
    }

    fn end(&mut self, name: &str) {
        match name {
            "w:pPrChange" | "w:rPrChange" => {
                self.replaced_depth = self.replaced_depth.saturating_sub(1);
            }
            _ if self.replaced_depth > 0 => {}
            "w:pPr" => self.in_ppr = false,
            "w:rPr" => self.in_rpr = false,
            "w:drawing" => self.drawing = false,
            _ => {}
        }
    }
}

/// The revision text under the open tracked changes is part of. Inserted text that was then
/// deleted is deleted.
fn current_revision(open: &[RevisionType]) -> RevisionType {
    if open.contains(&RevisionType::Deleted) {
        RevisionType::Deleted
    } else {
        open.last().copied().unwrap_or_default()
    }
}

/// The character a `w:sym` shows: its hexadecimal code read through the font it names.
fn symbol_character(e: &quick_xml::events::BytesStart) -> Option<char> {
    let code = u16::from_str_radix(&get_attr(e, "w:char")?, 16).ok()?;
    symbol_font::resolve(get_attr(e, "w:font").as_deref(), code)
}

/// A note's text as it is read: runs, a new one where hidden text begins or ends.
#[derive(Default)]
struct NoteText(Paragraph);

impl NoteText {
    fn push(&mut self, text: &str, hidden: bool) {
        match self.0.runs.last_mut() {
            Some(run) if run.style.hidden == hidden => run.text.push_str(text),
            _ => {
                let mut run = TextRun::plain(text);
                run.style.hidden = hidden;
                self.0.runs.push(run);
            }
        }
    }

    fn end_paragraph(&mut self) {
        if let Some(run) = self.0.runs.last_mut() {
            if !run.text.ends_with(char::is_whitespace) {
                run.text.push(' ');
            }
        }
    }

    /// The text without the whitespace at its ends.
    fn trimmed(mut self) -> Paragraph {
        let runs = &mut self.0.runs;
        while let Some(last) = runs.last_mut() {
            last.text.truncate(last.text.trim_end().len());
            if !last.text.is_empty() {
                break;
            }
            runs.pop();
        }
        while let Some(first) = runs.first_mut() {
            first.text = first.text.trim_start().to_string();
            if !first.text.is_empty() {
                break;
            }
            runs.remove(0);
        }
        self.0
    }
}

/// Who wrote each comment of comments.xml, by its id.
fn comment_authors(xml: &str) -> HashMap<String, String> {
    let mut authors = HashMap::new();
    let mut reader = crate::decode::reader_for(xml);
    let mut buf = Vec::new();
    while let Ok(event) = reader.read_event_into(&mut buf) {
        match event {
            quick_xml::events::Event::Start(e) if e.name().as_ref() == "w:comment" => {
                let attr = |name: &str| {
                    let found = e.attributes().flatten().find(|a| a.key.as_ref() == name);
                    found.map(|a| crate::decode::attr_value(&a).trim().to_string())
                };
                if let (Some(id), Some(author)) = (attr("w:id"), attr("w:author")) {
                    if !author.is_empty() {
                        authors.insert(id, author);
                    }
                }
            }
            quick_xml::events::Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    authors
}

/// Parse footnotes.xml, endnotes.xml or comments.xml into a map of id → the note's text, one paragraph whose
/// runs differ only in whether they are hidden.
///
/// `note_tag` should be `"w:footnote"`, `"w:endnote"` or `"w:comment"`.
/// Entries with `w:type="separator"` or `w:type="continuationSeparator"` are skipped.
fn parse_notes_xml(xml: &str, note_tag: &str, styles: &StyleMap) -> HashMap<String, Paragraph> {
    let mut notes = HashMap::new();
    let mut reader = crate::decode::reader_for(xml);
    reader.config_mut().trim_text(false);

    let mut buf = Vec::new();
    let mut current_id: Option<String> = None;
    let mut current = NoteText::default();
    let mut run_hidden = HiddenRun::new(styles);
    let mut in_note = false;
    let mut in_text = false;
    let mut removed: u32 = 0; // Inside text moved away or deleted
    let mut math = MathReader::default();

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(quick_xml::events::Event::Start(ref e)) => {
                if e.name().as_ref() == note_tag {
                    let mut id = None;
                    let mut note_type = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.as_ref() {
                            "w:id" => {
                                id = Some(attr.value.to_string());
                            }
                            "w:type" => {
                                note_type = Some(attr.value.to_string());
                            }
                            _ => {}
                        }
                    }
                    // Skip separator and continuationSeparator types
                    if let Some(ref t) = note_type {
                        if t == "separator" || t == "continuationSeparator" {
                            // Don't set in_note, so content is ignored
                            buf.clear();
                            continue;
                        }
                    }
                    if let Some(id_val) = id {
                        in_note = true;
                        current_id = Some(id_val);
                        current = NoteText::default();
                    }
                } else if in_note {
                    run_hidden.start(e.name().as_ref());
                    match e.name().as_ref() {
                        _ if math.is_open() => math.start(e),
                        "m:oMath" => math.start(e),
                        "w:del" | "w:moveFrom" => removed += 1,
                        "w:t" => in_text = removed == 0,
                        _ => {}
                    }
                }
            }
            Ok(quick_xml::events::Event::Empty(ref e)) if math.is_open() => math.empty(e),
            Ok(quick_xml::events::Event::Empty(ref e))
                if in_note && removed == 0 && e.name().as_ref() == "w:sym" =>
            {
                if let Some(symbol) = symbol_character(e) {
                    current.push(symbol.encode_utf8(&mut [0; 4]), run_hidden.is_hidden());
                }
            }
            Ok(quick_xml::events::Event::Empty(ref e))
                if in_note && removed == 0 && matches!(e.name().as_ref(), "w:br" | "w:cr") =>
            {
                current.push(" ", run_hidden.is_hidden());
            }
            Ok(quick_xml::events::Event::Empty(ref e)) if in_note => {
                run_hidden.property(styles, e);
            }
            Ok(quick_xml::events::Event::Text(ref e)) if math.is_open() => {
                math.text(&crate::decode::decode_text_lossy(e));
            }
            Ok(quick_xml::events::Event::GeneralRef(ref e)) if math.is_open() => {
                math.text(&crate::decode::resolve_general_ref(e));
            }
            Ok(quick_xml::events::Event::Text(ref e)) if in_note && in_text => {
                current.push(&crate::decode::decode_text_lossy(e), run_hidden.is_hidden());
            }
            Ok(quick_xml::events::Event::GeneralRef(ref e)) if in_note && in_text => {
                current.push(
                    &crate::decode::resolve_general_ref(e),
                    run_hidden.is_hidden(),
                );
            }
            Ok(quick_xml::events::Event::End(ref e)) => {
                if e.name().as_ref() == note_tag {
                    if in_note {
                        if let Some(id) = current_id.take() {
                            let note = std::mem::take(&mut current).trimmed();
                            if !note.runs.is_empty() {
                                notes.insert(id, note);
                            }
                        }
                        in_note = false;
                    }
                } else if math.is_open() {
                    if let Some(text) = math.end().filter(|_| removed == 0) {
                        current.push(&text, run_hidden.is_hidden());
                    }
                } else {
                    run_hidden.end(e.name().as_ref());
                    match e.name().as_ref() {
                        "w:t" => in_text = false,
                        "w:del" | "w:moveFrom" => removed = removed.saturating_sub(1),
                        // The note is one paragraph; where one of its own ends is a space.
                        "w:p" => current.end_paragraph(),
                        _ => {}
                    }
                }
            }
            Ok(quick_xml::events::Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    notes
}

/// Build an `InlineImage` from a VML `v:imagedata` or `v:fill` element, if it carries an
/// `r:id` relationship reference. `o:title` supplies the alt text.
///
/// VML appears standalone in legacy documents (typically .doc → .docx
/// conversions) via `w:pict`, and as the visual representation of embedded
/// OLE objects via `w:object`. VML inside `mc:Fallback` duplicates the
/// DrawingML `mc:Choice` and is skipped by the callers' fallback guards.
fn vml_inline_image(e: &quick_xml::events::BytesStart) -> Option<crate::model::InlineImage> {
    let mut rel_id = None;
    let mut title = None;
    for attr in e.attributes().flatten() {
        match attr.key.as_ref() {
            "r:id" => rel_id = Some(attr.value.to_string()),
            "o:title" => title = Some(crate::decode::attr_value(&attr)),
            _ => {}
        }
    }
    Some(crate::model::InlineImage {
        resource_id: rel_id?,
        alt_text: title,
        width: None,
        height: None,
        hidden: false,
    })
}

/// An attribute's value, references resolved (see [`crate::decode::attr_value`]).
fn get_attr(e: &quick_xml::events::BytesStart, key: &str) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|attr| attr.key.as_ref() == key)
        .map(|attr| crate::decode::attr_value(&attr))
}

/// Helper to get a boolean attribute value.
fn get_bool_attr(e: &quick_xml::events::BytesStart, key: &str) -> Option<bool> {
    for attr in e.attributes().flatten() {
        if attr.key.as_ref() == key {
            let val = attr.value.as_ref();
            return Some(val != "0" && val != "false");
        }
    }
    None
}

/// Append a re-serialized start tag (`<name attr="val">`) to a buffer that will
/// be parsed a second time. Text/attribute values are already-decoded, so they
/// are re-escaped here for the re-parse.
fn push_start_tag(buf: &mut String, e: &quick_xml::events::BytesStart) {
    buf.push('<');
    buf.push_str(e.name().as_ref());
    for attr in e.attributes().flatten() {
        buf.push_str(&format!(
            " {}=\"{}\"",
            attr.key.as_ref(),
            attr.value.as_ref()
        ));
    }
    buf.push('>');
}

/// Append a re-serialized empty-element tag (`<name attr="val"/>`) to a buffer.
fn push_empty_tag(buf: &mut String, e: &quick_xml::events::BytesStart) {
    buf.push('<');
    buf.push_str(e.name().as_ref());
    for attr in e.attributes().flatten() {
        buf.push_str(&format!(
            " {}=\"{}\"",
            attr.key.as_ref(),
            attr.value.as_ref()
        ));
    }
    buf.push_str("/>");
}

/// Append a re-serialized end tag (`</name>`) to a buffer.
fn push_end_tag(buf: &mut String, name: &str) {
    buf.push_str("</");
    buf.push_str(name);
    buf.push('>');
}

/// Escape XML special characters.
fn escape_xml(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
}

/// The description of a drawing (`wp:docPr descr`), if it has a non-blank one.
fn drawing_description(e: &quick_xml::events::BytesStart<'_>) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.as_ref() == "descr")
        .map(|a| crate::decode::attr_value(&a))
        .filter(|d| !d.trim().is_empty())
}

/// The image an `a:blip` shows: its `r:embed` relationship.
fn blip_image(
    e: &quick_xml::events::BytesStart<'_>,
    alt: &Option<String>,
    hidden: bool,
) -> Option<InlineImage> {
    let rel_id = e
        .attributes()
        .flatten()
        .find(|a| a.key.as_ref() == "r:embed")?
        .value
        .to_string();
    Some(InlineImage {
        resource_id: rel_id,
        alt_text: alt.clone(),
        width: None,
        height: None,
        hidden,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_face_of_the_body_text_does_not_extend_a_listing() {
        let line = |text: &str, code_block: bool| {
            let mut para = Paragraph::with_text(text);
            para.runs[0].style.font = Some("Courier New".into());
            para.code_block = code_block;
            Block::Paragraph(para)
        };
        let joined = |body_face: Option<&str>| {
            let mut blocks = [line("x = 1", true), line("Dear reader,", false)];
            extend_code_listings(&mut blocks, body_face);
            matches!(&blocks[1], Block::Paragraph(p) if p.code_block)
        };
        assert!(joined(Some("Times New Roman")));
        assert!(joined(None));
        assert!(!joined(Some("courier new")));
    }

    /// A container with no parts, for tests that parse a fragment of document XML. It must
    /// be a real (empty) ZIP archive: zero bytes are not one, and the tests that built their
    /// container from them returned early, unchecked, every time.
    fn empty_container() -> crate::container::OoxmlContainer {
        let bytes = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()))
            .finish()
            .expect("an empty archive")
            .into_inner();
        crate::container::OoxmlContainer::from_bytes(bytes).expect("an empty archive opens")
    }

    // =========================================================================
    // Whitespace Preservation Tests (GitHub Issue #2)
    // =========================================================================

    #[test]
    fn test_whitespace_preserved_between_runs() {
        // Test case from GitHub Issue #2: "DATE OF BIRTH" was becoming "DATEOFBIRTH"
        // When xml:space="preserve" is used, spaces must be preserved
        let xml = r#"<w:p>
            <w:r><w:t>DATE</w:t></w:r>
            <w:r><w:t xml:space="preserve"> </w:t></w:r>
            <w:r><w:t>OF</w:t></w:r>
            <w:r><w:t xml:space="preserve"> </w:t></w:r>
            <w:r><w:t>BIRTH</w:t></w:r>
        </w:p>"#;

        // Create a minimal container just for testing paragraph parsing
        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        // The text should have spaces preserved
        assert!(
            text.contains("DATE") && text.contains("OF") && text.contains("BIRTH"),
            "Expected 'DATE OF BIRTH' with spaces, got: '{}'",
            text
        );
        // Check that spaces are actually there
        assert!(
            text.contains(' '),
            "Expected spaces between words, got: '{}'",
            text
        );
    }

    #[test]
    fn test_whitespace_leading_trailing_preserved() {
        // Test leading/trailing whitespace with xml:space="preserve"
        let xml = r#"<w:p>
            <w:r><w:t xml:space="preserve">  Hello World  </w:t></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        // Leading/trailing spaces should be preserved
        assert!(
            text.starts_with("  ") || text.contains("  Hello"),
            "Expected leading spaces, got: '{}'",
            text
        );
    }

    #[test]
    fn test_tab_character_handling() {
        // Test <w:tab/> element is converted to tab character
        let xml = r#"<w:p>
            <w:r>
                <w:t>Column1</w:t>
            </w:r>
            <w:r>
                <w:tab/>
            </w:r>
            <w:r>
                <w:t>Column2</w:t>
            </w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        assert!(
            text.contains('\t'),
            "Expected tab character between columns, got: '{}'",
            text
        );
        assert!(
            text.contains("Column1") && text.contains("Column2"),
            "Expected both column texts, got: '{}'",
            text
        );
    }

    #[test]
    fn test_multiple_spaces_preserved() {
        // Test multiple consecutive spaces are preserved
        let xml = r#"<w:p>
            <w:r><w:t xml:space="preserve">Word1     Word2</w:t></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        // Multiple spaces should be preserved
        assert!(
            text.contains("     "),
            "Expected 5 consecutive spaces, got: '{}'",
            text
        );
    }

    #[test]
    fn test_carriage_return_handling() {
        // Test <w:cr/> element creates line break
        let xml = r#"<w:p>
            <w:r>
                <w:t>Line1</w:t>
                <w:cr/>
                <w:t>Line2</w:t>
            </w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();

        // Check that we have a line break somewhere
        let has_line_break = para.runs.iter().any(|r| r.line_break);
        assert!(has_line_break, "Expected line break from <w:cr/>");
    }

    #[test]
    fn test_non_breaking_hyphen() {
        // Test <w:noBreakHyphen/> is converted to non-breaking hyphen Unicode
        let xml = r#"<w:p>
            <w:r>
                <w:t>non</w:t>
                <w:noBreakHyphen/>
                <w:t>breaking</w:t>
            </w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        // Should contain non-breaking hyphen (U+2011) or at least the text parts
        assert!(
            text.contains("non") && text.contains("breaking"),
            "Expected 'non' and 'breaking' text, got: '{}'",
            text
        );
        assert!(
            text.contains('\u{2011}'),
            "Expected non-breaking hyphen U+2011, got: '{}'",
            text
        );
    }

    // =========================================================================
    // Tracked Changes Tests (Revisions)
    // =========================================================================

    #[test]
    fn test_tracked_changes_insertion() {
        // Test <w:ins> element marks text as inserted
        let xml = r#"<w:p>
            <w:r><w:t>Original </w:t></w:r>
            <w:ins>
                <w:r><w:t>inserted </w:t></w:r>
            </w:ins>
            <w:r><w:t>text</w:t></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();

        // Check that we have an inserted revision
        let has_inserted = para
            .runs
            .iter()
            .any(|r| r.revision == RevisionType::Inserted);
        assert!(has_inserted, "Expected to find inserted revision");

        // The inserted text should be marked
        let inserted_text: String = para
            .runs
            .iter()
            .filter(|r| r.revision == RevisionType::Inserted)
            .map(|r| r.text.as_str())
            .collect();
        assert!(
            inserted_text.contains("inserted"),
            "Expected 'inserted' text in revision, got: '{}'",
            inserted_text
        );
    }

    #[test]
    fn test_tracked_changes_deletion() {
        // Test <w:del> element marks text as deleted
        let xml = r#"<w:p>
            <w:r><w:t>Keep this </w:t></w:r>
            <w:del>
                <w:r><w:t>deleted </w:t></w:r>
            </w:del>
            <w:r><w:t>text</w:t></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();

        // Check that we have a deleted revision
        let has_deleted = para
            .runs
            .iter()
            .any(|r| r.revision == RevisionType::Deleted);
        assert!(has_deleted, "Expected to find deleted revision");

        // The deleted text should be marked
        let deleted_text: String = para
            .runs
            .iter()
            .filter(|r| r.revision == RevisionType::Deleted)
            .map(|r| r.text.as_str())
            .collect();
        assert!(
            deleted_text.contains("deleted"),
            "Expected 'deleted' text in revision, got: '{}'",
            deleted_text
        );
    }

    // =========================================================================
    // Footnote / Endnote Tests
    // =========================================================================

    #[test]
    fn test_parse_footnotes_xml() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:footnote w:id="0" w:type="separator">
                <w:p><w:r><w:t>___</w:t></w:r></w:p>
            </w:footnote>
            <w:footnote w:id="1" w:type="continuationSeparator">
                <w:p><w:r><w:t>---</w:t></w:r></w:p>
            </w:footnote>
            <w:footnote w:id="2">
                <w:p><w:r><w:t>This is footnote two.</w:t></w:r></w:p>
            </w:footnote>
            <w:footnote w:id="3">
                <w:p><w:r><w:t>Another footnote.</w:t></w:r></w:p>
            </w:footnote>
        </w:footnotes>"#;

        let notes = parse_notes_xml(xml, "w:footnote", &StyleMap::default());

        // Separator and continuationSeparator should be skipped
        assert!(!notes.contains_key("0"), "separator should be skipped");
        assert!(
            !notes.contains_key("1"),
            "continuationSeparator should be skipped"
        );

        // Content footnotes should be parsed
        assert_eq!(
            notes.get("2").unwrap().plain_text(),
            "This is footnote two."
        );
        assert_eq!(notes.get("3").unwrap().plain_text(), "Another footnote.");
        assert_eq!(notes.len(), 2);
    }

    #[test]
    fn test_parse_endnotes_xml() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:endnote w:id="0" w:type="separator">
                <w:p><w:r><w:t>___</w:t></w:r></w:p>
            </w:endnote>
            <w:endnote w:id="1">
                <w:p><w:r><w:t>Endnote content here.</w:t></w:r></w:p>
            </w:endnote>
        </w:endnotes>"#;

        let notes = parse_notes_xml(xml, "w:endnote", &StyleMap::default());

        assert!(!notes.contains_key("0"), "separator should be skipped");
        assert_eq!(
            notes.get("1").unwrap().plain_text(),
            "Endnote content here."
        );
        assert_eq!(notes.len(), 1);
    }

    #[test]
    fn test_footnote_multi_run_text() {
        // Footnote with multiple runs should concatenate text
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:footnote w:id="1">
                <w:p>
                    <w:r><w:t>First </w:t></w:r>
                    <w:r><w:t>second </w:t></w:r>
                    <w:r><w:t>third.</w:t></w:r>
                </w:p>
            </w:footnote>
        </w:footnotes>"#;

        let notes = parse_notes_xml(xml, "w:footnote", &StyleMap::default());
        assert_eq!(notes.get("1").unwrap().plain_text(), "First second third.");
    }

    #[test]
    fn test_parse_notes_xml_preserves_raw_malformed_entity() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:footnote w:id="2">
                <w:p><w:r><w:t>Footnote &bogus; text</w:t></w:r></w:p>
            </w:footnote>
        </w:footnotes>"#;

        let notes = parse_notes_xml(xml, "w:footnote", &StyleMap::default());
        assert_eq!(
            notes.get("2").unwrap().plain_text(),
            "Footnote &bogus; text"
        );
    }

    #[test]
    fn test_footnote_reference_in_paragraph() {
        // Test that w:footnoteReference inserts [^N] marker
        let xml = r#"<w:p>
            <w:r><w:t>Some text</w:t></w:r>
            <w:r><w:footnoteReference w:id="2"/></w:r>
            <w:r><w:t> more text</w:t></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut footnotes = HashMap::new();
        footnotes.insert("2".to_string(), Paragraph::with_text("Footnote content"));

        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes,
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        assert!(
            text.contains("[^2]"),
            "Expected footnote reference [^2], got: '{}'",
            text
        );
        assert!(
            text.contains("Some text"),
            "Expected original text, got: '{}'",
            text
        );
    }

    #[test]
    fn test_endnote_reference_in_paragraph() {
        // Test that w:endnoteReference inserts [^eN] marker
        let xml = r#"<w:p>
            <w:r><w:t>Text with endnote</w:t></w:r>
            <w:r><w:endnoteReference w:id="1"/></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut endnotes = HashMap::new();
        endnotes.insert("1".to_string(), Paragraph::with_text("Endnote content"));

        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(),
            endnotes,
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        assert!(
            text.contains("[^e1]"),
            "Expected endnote reference [^e1], got: '{}'",
            text
        );
    }

    #[test]
    fn test_footnote_reference_skipped_when_no_content() {
        // If the footnote id doesn't exist in the map, no marker should be inserted
        let xml = r#"<w:p>
            <w:r><w:t>Text</w:t></w:r>
            <w:r><w:footnoteReference w:id="99"/></w:r>
        </w:p>"#;

        let container = empty_container();
        let mut parser = DocxParser {
            unread_diagrams: 0,
            container,
            styles: StyleMap::default(),
            numbering: NumberingMap::default(),
            relationships: crate::container::Relationships::default(),
            footnotes: HashMap::new(), // No footnotes
            endnotes: HashMap::new(),
            comments: HashMap::new(),
        };

        let para = parser.parse_paragraph(xml).unwrap();
        let text = para.plain_text();

        assert!(
            !text.contains("[^"),
            "Should not insert marker for unknown footnote, got: '{}'",
            text
        );
    }

    #[test]
    fn test_empty_footnote_skipped() {
        // Footnotes with only whitespace should not be included
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:footnote w:id="1">
                <w:p><w:r><w:t>   </w:t></w:r></w:p>
            </w:footnote>
            <w:footnote w:id="2">
                <w:p><w:r><w:t>Real content.</w:t></w:r></w:p>
            </w:footnote>
        </w:footnotes>"#;

        let notes = parse_notes_xml(xml, "w:footnote", &StyleMap::default());
        assert!(
            !notes.contains_key("1"),
            "Whitespace-only note should be skipped"
        );
        assert_eq!(notes.get("2").unwrap().plain_text(), "Real content.");
    }

    #[test]
    fn test_parse_header_footer_xml_basic() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:p>
                <w:r><w:t>Company Name</w:t></w:r>
            </w:p>
            <w:p>
                <w:r><w:t>Confidential</w:t></w:r>
            </w:p>
        </w:hdr>"#;

        let paragraphs = empty_test_parser().parse_header_footer_xml(xml);
        assert_eq!(paragraphs.len(), 2);
        assert_eq!(paragraphs[0].plain_text(), "Company Name");
        assert_eq!(paragraphs[1].plain_text(), "Confidential");
    }

    #[test]
    fn test_parse_header_footer_xml_empty_paragraphs_skipped() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:p></w:p>
            <w:p>
                <w:r><w:t>Page 1</w:t></w:r>
            </w:p>
            <w:p>
                <w:r><w:t>   </w:t></w:r>
            </w:p>
        </w:ftr>"#;

        let paragraphs = empty_test_parser().parse_header_footer_xml(xml);
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].plain_text(), "Page 1");
    }

    #[test]
    fn test_parse_header_footer_xml_multiple_runs() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:p>
                <w:r><w:t>Draft - </w:t></w:r>
                <w:r><w:t>Do Not Distribute</w:t></w:r>
            </w:p>
        </w:hdr>"#;

        let paragraphs = empty_test_parser().parse_header_footer_xml(xml);
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].plain_text(), "Draft - Do Not Distribute");
    }

    #[test]
    fn test_parse_header_footer_xml_preserves_raw_malformed_entity() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:p><w:r><w:t>Footer &bogus; text</w:t></w:r></w:p>
        </w:ftr>"#;

        let paragraphs = empty_test_parser().parse_header_footer_xml(xml);
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].plain_text(), "Footer &bogus; text");
    }

    #[test]
    fn test_parse_header_footer_xml_empty() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
        <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        </w:hdr>"#;

        let paragraphs = empty_test_parser().parse_header_footer_xml(xml);
        assert!(paragraphs.is_empty());
    }

    // =========================================================================
    // Text Box Content Extraction Tests (w:txbxContent)
    // =========================================================================

    /// A package whose main document part holds bytes that are not UTF-8. Construction
    /// succeeds -- it does not read that part -- and `parse` fails, which is exactly the
    /// path a lenient stream takes when the whole document cannot be parsed.
    fn docx_with_unreadable_document() -> Vec<u8> {
        use std::io::{Cursor, Write};
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();
        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();
        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(b"<w:document>caf\xe9</w:document>").unwrap();
        zip.finish().unwrap().into_inner()
    }

    /// Counts the events a lenient stream delivers when every callback returns `flow`.
    fn lenient_events_after_a_failed_parse(flow: std::ops::ControlFlow<()>) -> usize {
        let mut parser = DocxParser::from_bytes(docx_with_unreadable_document()).unwrap();
        let opts = crate::streaming::SectionStreamOptions {
            lenient: true,
            ..Default::default()
        };
        let mut events = 0;
        parser
            .for_each_section(opts, |_| {
                events += 1;
                flow
            })
            .unwrap();
        events
    }

    /// Control: a consumer that keeps going sees start, the failure, and the end -- so the
    /// failure path is really the one being exercised below.
    #[test]
    fn test_lenient_stream_reports_a_failed_parse_as_three_events() {
        assert_eq!(
            lenient_events_after_a_failed_parse(std::ops::ControlFlow::Continue(())),
            3
        );
    }

    /// `ControlFlow::Break` stops the stream -- the streaming API's documented contract,
    /// which the PPTX and XLSX streams keep on every event. This path used to ignore it.
    #[test]
    fn test_lenient_stream_stops_when_the_consumer_breaks_after_a_failed_parse() {
        assert_eq!(
            lenient_events_after_a_failed_parse(std::ops::ControlFlow::Break(())),
            1,
            "Break on DocumentStart must end the stream"
        );
    }

    const EMPTY_DOCUMENT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;

    /// A body paragraph whose style has outline level 0 becomes a level-1 heading; the
    /// paragraph after it, with no style, stays body text.
    #[test]
    fn test_heading_style_makes_a_body_paragraph_a_heading() {
        use crate::model::HeadingLevel;

        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Introduction</w:t></w:r></w:p>
    <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
  </w:body>
</w:document>"#;
        let styles = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="Heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>"#;
        let data = create_docx_with_parts(
            document_xml,
            EMPTY_DOCUMENT_RELS,
            &[("word/styles.xml", styles)],
        );
        let doc = DocxParser::from_bytes(data).unwrap().parse().unwrap();

        let paras: Vec<&crate::model::Paragraph> = doc.sections[0]
            .content
            .iter()
            .filter_map(|block| match block {
                crate::model::Block::Paragraph(p) => Some(p),
                _ => None,
            })
            .collect();
        assert_eq!(paras[0].plain_text(), "Introduction");
        assert_eq!(paras[0].heading, HeadingLevel::H1);
        assert_eq!(paras[1].plain_text(), "Body text");
        assert!(!paras[1].heading.is_heading());
    }

    /// An internal image relationship whose media part exists becomes one image resource,
    /// keyed by the relationship id and carrying the part's bytes.
    #[test]
    fn test_image_relationship_becomes_a_resource() {
        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body><w:p><w:r><w:drawing><a:blip r:embed="rIdImg"/></w:drawing></w:r></w:p></w:body>
</w:document>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"#;
        let data = create_docx_with_parts(
            document_xml,
            rels,
            &[("word/media/image1.png", "stand-in image bytes")],
        );
        let doc = DocxParser::from_bytes(data).unwrap().parse().unwrap();

        assert_eq!(doc.resources.len(), 1);
        let resource = &doc.resources["rIdImg"];
        assert!(resource.is_image());
        assert_eq!(resource.filename.as_deref(), Some("image1.png"));
        assert_eq!(resource.data, b"stand-in image bytes");
    }

    /// A picture whose `a:blip` carries an extension list (an SVG original, an HD Photo
    /// layer) arrives as a start tag, not an empty one. It must still be an image — in a
    /// body paragraph and in a table cell, which are read by separate paths — and its
    /// companions must be marked as belonging to it.
    #[test]
    fn test_blip_with_extension_list_is_an_image_and_its_companions_are_marked() {
        let picture = r#"<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1" descr="Site plan"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdPng"><a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps><a14:imgLayer r:embed="rIdWdp"/></a14:imgProps></a:ext><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rIdSvg"/></a:ext></a:extLst></a:blip></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
        let document_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
            xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>{picture}</w:p>
    <w:tbl><w:tr><w:tc><w:p>{picture}</w:p></w:tc></w:tr></w:tbl>
  </w:body>
</w:document>"#
        );
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.svg"/>
  <Relationship Id="rIdWdp" Type="http://schemas.microsoft.com/office/2007/relationships/hdphoto" Target="media/hdphoto1.wdp"/>
</Relationships>"#;
        let data = create_docx_with_parts(
            &document_xml,
            rels,
            &[
                ("word/media/image1.png", "png"),
                ("word/media/image2.svg", "<svg/>"),
                ("word/media/hdphoto1.wdp", "wdp"),
            ],
        );
        let doc = DocxParser::from_bytes(data).unwrap().parse().unwrap();

        let body_images: Vec<_> = doc.sections[0]
            .content
            .iter()
            .filter_map(|b| match b {
                Block::Paragraph(p) => Some(p.images.iter()),
                _ => None,
            })
            .flatten()
            .map(|i| (i.resource_id.as_str(), i.alt_text.as_deref()))
            .collect();
        assert_eq!(body_images, [("rIdPng", Some("Site plan"))]);

        let cell_images: Vec<_> = doc.sections[0]
            .content
            .iter()
            .filter_map(|b| match b {
                Block::Table(t) => Some(t),
                _ => None,
            })
            .flat_map(|t| t.rows.iter().flat_map(|r| r.cells.iter()))
            .flat_map(|c| c.content.iter().flat_map(|p| p.images.iter()))
            .map(|i| i.resource_id.as_str())
            .collect();
        assert_eq!(cell_images, ["rIdPng"]);

        assert_eq!(doc.resources.len(), 3);
        let png = &doc.resources["rIdPng"];
        assert_eq!(png.role, crate::model::ResourceRole::Primary);
        assert_eq!(png.alt_text.as_deref(), Some("Site plan"));
        let svg = &doc.resources["rIdSvg"];
        assert_eq!(svg.role, crate::model::ResourceRole::Alternate);
        assert_eq!(svg.companion_of.as_deref(), Some("rIdPng"));
        let wdp = &doc.resources["rIdWdp"];
        assert_eq!(wdp.role, crate::model::ResourceRole::Layer);
        assert_eq!(wdp.companion_of.as_deref(), Some("rIdPng"));

        let md =
            crate::render::to_markdown(&doc, &crate::render::RenderOptions::default()).unwrap();
        assert!(
            md.contains("Site plan"),
            "the picture must reach Markdown:\n{md}"
        );
    }

    /// Helper to create a minimal DOCX in memory with given document.xml content.
    fn create_minimal_docx(document_xml: &str) -> Vec<u8> {
        create_minimal_docx_with_document_rels(
            document_xml,
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#,
            ),
        )
    }

    fn create_minimal_docx_with_document_rels(
        document_xml: &str,
        document_rels_xml: Option<&str>,
    ) -> Vec<u8> {
        use std::io::{Cursor, Write};
        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);

        // [Content_Types].xml
        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

        // _rels/.rels
        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

        if let Some(document_rels_xml) = document_rels_xml {
            // word/_rels/document.xml.rels
            zip.start_file("word/_rels/document.xml.rels", options)
                .unwrap();
            zip.write_all(document_rels_xml.as_bytes()).unwrap();
        }

        // word/document.xml
        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(document_xml.as_bytes()).unwrap();

        zip.finish().unwrap().into_inner()
    }

    /// Build a minimal DOCX with a single extra optional part containing
    /// CP-1252 bytes (e.g. raw `Café`), which is valid XML syntactically but
    /// not valid UTF-8 / UTF-16. Used to verify that `read_xml_optional`
    /// surfaces `Error::Encoding` rather than silently treating the part as
    /// absent.
    fn create_minimal_docx_with_malformed_optional_part(extra_part_path: &str) -> Vec<u8> {
        use std::io::{Cursor, Write};
        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p/></w:body>
</w:document>"#,
        )
        .unwrap();

        zip.start_file(extra_part_path, options).unwrap();
        zip.write_all(b"<?xml version=\"1.0\"?><root>Caf\xe9</root>")
            .unwrap();

        zip.finish().unwrap().into_inner()
    }

    #[test]
    fn test_docx_non_utf8_optional_parts_surface_encoding_error() {
        // Optional DOCX parts with malformed (non-UTF-8/UTF-16) byte content
        // must surface Error::Encoding instead of being silently dropped as
        // if the part were absent.
        for part_path in &[
            "word/styles.xml",
            "word/numbering.xml",
            "word/footnotes.xml",
            "word/endnotes.xml",
        ] {
            let data = create_minimal_docx_with_malformed_optional_part(part_path);
            let err = match DocxParser::from_bytes(data) {
                Ok(_) => panic!("malformed {part_path} must surface Error::Encoding"),
                Err(err) => err,
            };
            assert!(
                matches!(err, Error::Encoding(_)),
                "expected Error::Encoding for {part_path}, got {err:?}"
            );
        }
    }

    fn empty_test_parser() -> DocxParser {
        DocxParser::from_bytes(create_minimal_docx(
            r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p/></w:body>
</w:document>"#,
        ))
        .unwrap()
    }

    #[test]
    fn test_textbox_content_extracted() {
        // Text box via w:drawing > wps:txbx > w:txbxContent
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p>
      <w:r>
        <w:t>Normal paragraph</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:drawing>
          <wps:wsp>
            <wps:txbx>
              <w:txbxContent>
                <w:p>
                  <w:r><w:t>Text box content here</w:t></w:r>
                </w:p>
              </w:txbxContent>
            </wps:txbx>
          </wps:wsp>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let text = doc.plain_text();

        assert!(
            text.contains("Normal paragraph"),
            "Should contain normal paragraph text"
        );
        assert!(
            text.contains("Text box content here"),
            "Should contain text box content, got: {}",
            text
        );
    }

    // A table nested inside a text box (which lives inside a paragraph) must not
    // be treated as a body-level table. Its text is extracted via the text-box
    // path; entering table mode for it left an empty table shell (all cells
    // blank, since the cell text was captured separately) as a spurious block.
    #[test]
    fn test_textbox_with_table_does_not_emit_empty_body_table() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wps:wsp>
            <wps:txbx>
              <w:txbxContent>
                <w:tbl>
                  <w:tr><w:tc><w:p><w:r><w:t>TextboxTableCell</w:t></w:r></w:p></w:tc></w:tr>
                </w:tbl>
              </w:txbxContent>
            </wps:txbx>
          </wps:wsp>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        assert!(
            doc.plain_text().contains("TextboxTableCell"),
            "text box table text lost, got: {:?}",
            doc.plain_text()
        );
        let table_blocks = doc.sections[0]
            .content
            .iter()
            .filter(|b| matches!(b, crate::model::Block::Table(_)))
            .count();
        assert_eq!(
            table_blocks, 0,
            "text-box table must not surface as a body table block"
        );
    }

    #[test]
    fn test_docx_allows_missing_document_relationships_when_unused() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>
</w:document>"#;

        let data = create_minimal_docx_with_document_rels(doc_xml, None);
        let mut parser = DocxParser::from_bytes(data)
            .expect("missing document relationships should be optional");
        let doc = parser.parse().unwrap();

        assert_eq!(doc.plain_text(), "Hello");
    }

    #[test]
    fn test_docx_rejects_malformed_document_relationships() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body>
</w:document>"#;

        let data = create_minimal_docx_with_document_rels(doc_xml, Some("<Relationships"));
        let err = DocxParser::from_bytes(data)
            .err()
            .expect("malformed document relationships should fail");

        match err {
            Error::XmlParseWithContext { location, .. } => {
                assert_eq!(location, "word/_rels/document.xml.rels")
            }
            other => panic!("expected malformed document rels error, got {other:?}"),
        }
    }

    #[test]
    fn test_docx_body_malformed_entity_preserves_raw_text() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Hello &bogus; body</w:t></w:r></w:p></w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        assert_eq!(doc.plain_text(), "Hello &bogus; body");
    }

    #[test]
    fn test_docx_textbox_malformed_entity_preserves_raw_text() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wps:wsp>
            <wps:txbx>
              <w:txbxContent>
                <w:p><w:r><w:t>Box &bogus; text</w:t></w:r></w:p>
              </w:txbxContent>
            </wps:txbx>
          </wps:wsp>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        assert!(doc.plain_text().contains("Box &bogus; text"));
    }

    #[test]
    fn test_docx_nested_table_malformed_entity_preserves_raw_text() {
        let mut parser = empty_test_parser();
        let xml = r#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:tr>
    <w:tc>
      <w:tbl>
        <w:tr>
          <w:tc>
            <w:p><w:r><w:t>Inner &bogus; table</w:t></w:r></w:p>
          </w:tc>
        </w:tr>
      </w:tbl>
    </w:tc>
  </w:tr>
</w:tbl>"#;

        let table = parser.parse_table(xml).unwrap();

        assert_eq!(
            table.rows[0].cells[0].nested_tables[0].rows[0].cells[0].plain_text(),
            "Inner &bogus; table"
        );
    }

    #[test]
    fn tables_nested_thousands_deep_are_read_to_a_bounded_depth() {
        // A table inside a table cell, 5000 deep, with a word at every level. Reading it used to
        // recurse once per level and overflow the stack.
        let depth = 5000;
        let mut xml = String::from(
            r#"<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
        );
        for level in 0..depth {
            xml.push_str(&format!(
                "<w:tr><w:tc><w:p><w:r><w:t>L{level}</w:t></w:r></w:p>"
            ));
            xml.push_str("<w:tbl>");
        }
        for _ in 0..depth {
            xml.push_str("</w:tbl></w:tc></w:tr>");
        }
        xml.push_str("</w:tbl>");
        // The nesting runs in a thread of its own, small, as a stack overflow is not recoverable.
        let table = std::thread::Builder::new()
            .stack_size(2 << 20)
            .spawn(move || empty_test_parser().parse_table(&xml).unwrap())
            .unwrap()
            .join()
            .expect("the deeply nested table is read without overflowing the stack");
        let mut levels = 0;
        let mut at = &table;
        while let Some(inner) = at.rows[0].cells[0].nested_tables.first() {
            levels += 1;
            at = inner;
        }
        assert_eq!(levels, MAX_TABLE_NESTING as usize);
        assert_eq!(table.rows[0].cells[0].plain_text(), "L0");
    }

    #[test]
    fn test_textbox_mc_alternate_content_no_duplication() {
        // mc:AlternateContent with text box in both Choice and Fallback
        // Should only extract once (from Choice branch)
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:v="urn:schemas-microsoft-com:vml">
  <w:body>
    <w:p>
      <w:r>
        <mc:AlternateContent>
          <mc:Choice>
            <w:drawing>
              <wps:wsp>
                <wps:txbx>
                  <w:txbxContent>
                    <w:p>
                      <w:r><w:t>Unique text box</w:t></w:r>
                    </w:p>
                  </w:txbxContent>
                </wps:txbx>
              </wps:wsp>
            </w:drawing>
          </mc:Choice>
          <mc:Fallback>
            <w:pict>
              <v:shape>
                <v:textbox>
                  <w:txbxContent>
                    <w:p>
                      <w:r><w:t>Unique text box</w:t></w:r>
                    </w:p>
                  </w:txbxContent>
                </v:textbox>
              </v:shape>
            </w:pict>
          </mc:Fallback>
        </mc:AlternateContent>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let text = doc.plain_text();

        // Count occurrences - should appear exactly once
        let count = text.matches("Unique text box").count();
        assert_eq!(
            count, 1,
            "Text box content should appear exactly once, not duplicated. Full text: {}",
            text
        );
    }

    /// First paragraph's inline images, for VML extraction assertions.
    fn first_paragraph_images(doc: &Document) -> &[crate::model::InlineImage] {
        for block in &doc.sections[0].content {
            if let Block::Paragraph(para) = block {
                return &para.images;
            }
        }
        panic!("no paragraph found in first section");
    }

    #[test]
    fn test_vml_pict_image_extracted() {
        // Legacy documents (typically .doc → .docx conversions) embed images
        // as standalone VML: w:pict > v:shape > v:imagedata[@r:id].
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <w:pict>
          <v:shape style="width:100pt;height:50pt">
            <v:imagedata r:id="rId5" o:title="legacy image"/>
          </v:shape>
        </w:pict>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let images = first_paragraph_images(&doc);
        assert_eq!(images.len(), 1, "VML image not extracted");
        assert_eq!(images[0].resource_id, "rId5");
        assert_eq!(images[0].alt_text.as_deref(), Some("legacy image"));
    }

    #[test]
    fn test_shape_picture_fill_is_an_image() {
        // A DrawingML shape filled with a picture (wps:wsp > wps:spPr > a:blipFill) and a
        // VML shape filled with one (v:fill[@r:id]) show that image like a picture does;
        // a VML fill without r:id is a colour and shows none.
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:o="urn:schemas-microsoft-com:office:office"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Rectangle 1" descr="Harbour at dusk"/>
      <a:graphic><a:graphicData><wps:wsp><wps:spPr><a:blipFill><a:blip r:embed="rId8"/></a:blipFill></wps:spPr></wps:wsp></a:graphicData></a:graphic>
    </wp:inline></w:drawing></w:r></w:p>
    <w:p><w:r><w:pict>
      <v:rect><v:fill type="frame" r:id="rId9" o:title="Paper texture"/></v:rect>
      <v:rect><v:fill type="solid" color="red"/></v:rect>
    </w:pict></w:r></w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let images: Vec<_> = doc
            .sections
            .iter()
            .flat_map(|s| s.content.iter())
            .filter_map(|b| match b {
                Block::Paragraph(p) => Some(p),
                _ => None,
            })
            .flat_map(|p| p.images.iter())
            .map(|i| (i.resource_id.as_str(), i.alt_text.as_deref()))
            .collect();
        assert_eq!(
            images,
            [
                ("rId8", Some("Harbour at dusk")),
                ("rId9", Some("Paper texture"))
            ]
        );
    }

    /// A page background filled with a picture (`w:background` with a VML fill) is drawn on
    /// every page: the section references it, the text does not.
    #[test]
    fn test_page_background_picture_is_referenced_by_the_section() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:background w:color="FFFFFF"><v:background id="_x0000_s1025"><v:fill r:id="rId5" type="frame"/></v:background></w:background>
  <w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:body>
</w:document>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/paper.png"/>
</Relationships>"#;
        let data = create_minimal_docx_with_document_rels(doc_xml, Some(rels));
        let doc = DocxParser::from_bytes(data).unwrap().parse().unwrap();

        assert_eq!(doc.sections[0].background_image.as_deref(), Some("rId5"));
        assert!(doc.sections[0]
            .content
            .iter()
            .all(|b| matches!(b, Block::Paragraph(p) if p.images.is_empty())));

        // A colour background (no picture) references nothing.
        let plain = doc_xml.replace(r#"<v:fill r:id="rId5" type="frame"/>"#, "");
        let data = create_minimal_docx_with_document_rels(&plain, Some(rels));
        let doc = DocxParser::from_bytes(data).unwrap().parse().unwrap();
        assert_eq!(doc.sections[0].background_image, None);
    }

    #[test]
    fn test_vml_object_image_extracted() {
        // Embedded OLE objects (w:object) carry their visual as v:imagedata.
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <w:object>
          <v:shape><v:imagedata r:id="rId7"/></v:shape>
        </w:object>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let images = first_paragraph_images(&doc);
        assert_eq!(images.len(), 1, "w:object VML image not extracted");
        assert_eq!(images[0].resource_id, "rId7");
    }

    #[test]
    fn test_vml_fallback_image_not_duplicated() {
        // mc:AlternateContent pairs a DrawingML Choice with a VML Fallback
        // for the same picture — only the Choice branch must produce an image.
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <mc:AlternateContent>
          <mc:Choice>
            <w:drawing>
              <a:blip r:embed="rId3"/>
            </w:drawing>
          </mc:Choice>
          <mc:Fallback>
            <w:pict>
              <v:shape><v:imagedata r:id="rId3"/></v:shape>
            </w:pict>
          </mc:Fallback>
        </mc:AlternateContent>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let images = first_paragraph_images(&doc);
        assert_eq!(
            images.len(),
            1,
            "fallback VML must not duplicate the Choice image"
        );
        assert_eq!(images[0].resource_id, "rId3");
    }

    #[test]
    fn test_vml_pict_image_in_table_cell() {
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p>
            <w:r>
              <w:pict>
                <v:shape><v:imagedata r:id="rId9"/></v:shape>
              </w:pict>
            </w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let table = doc.sections[0]
            .content
            .iter()
            .find_map(|b| match b {
                Block::Table(t) => Some(t),
                _ => None,
            })
            .expect("table missing");
        let images = &table.rows[0].cells[0].content[0].images;
        assert_eq!(images.len(), 1, "VML image in table cell not extracted");
        assert_eq!(images[0].resource_id, "rId9");
    }

    #[test]
    fn test_vml_fallback_image_not_duplicated_in_table_cell() {
        // Same AlternateContent dedup contract as the body-paragraph path:
        // the table-cell parser must not extract the Fallback VML copy.
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p>
            <w:r>
              <mc:AlternateContent>
                <mc:Choice>
                  <w:drawing>
                    <a:blip r:embed="rId4"/>
                  </w:drawing>
                </mc:Choice>
                <mc:Fallback>
                  <w:pict>
                    <v:shape><v:imagedata r:id="rId4"/></v:shape>
                  </w:pict>
                </mc:Fallback>
              </mc:AlternateContent>
            </w:r>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let table = doc.sections[0]
            .content
            .iter()
            .find_map(|b| match b {
                Block::Table(t) => Some(t),
                _ => None,
            })
            .expect("table missing");
        let images = &table.rows[0].cells[0].content[0].images;
        assert_eq!(
            images.len(),
            1,
            "fallback VML must not duplicate the Choice image in a table cell"
        );
        assert_eq!(images[0].resource_id, "rId4");
    }

    #[test]
    fn test_textbox_multiple_paragraphs() {
        // Text box with multiple paragraphs
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wps:wsp>
            <wps:txbx>
              <w:txbxContent>
                <w:p>
                  <w:r><w:t>First text box paragraph</w:t></w:r>
                </w:p>
                <w:p>
                  <w:r><w:t>Second text box paragraph</w:t></w:r>
                </w:p>
              </w:txbxContent>
            </wps:txbx>
          </wps:wsp>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let text = doc.plain_text();

        assert!(
            text.contains("First text box paragraph"),
            "Should contain first text box paragraph"
        );
        assert!(
            text.contains("Second text box paragraph"),
            "Should contain second text box paragraph"
        );
    }

    #[test]
    fn test_docx_chart_invalid_numeric_value_propagates_error() {
        use std::io::{Cursor, Write};
        use zip::write::SimpleFileOptions;

        let chart_xml = r#"<?xml version="1.0"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart><c:plotArea><c:lineChart>
    <c:ser>
      <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>S</c:v></c:pt></c:strCache></c:strRef></c:tx>
      <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt></c:strCache></c:strRef></c:cat>
      <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>not-a-number</c:v></c:pt></c:numCache></c:numRef></c:val>
    </c:ser>
  </c:lineChart></c:plotArea></c:chart>
</c:chartSpace>"#;

        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <w:body>
    <w:p><w:r><w:drawing>
      <a:graphic><a:graphicData>
        <c:chart r:id="rIdChart"/>
      </a:graphicData></a:graphic>
    </w:drawing></w:r></w:p>
  </w:body>
</w:document>"#;

        let document_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>
</Relationships>"#;

        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(document_xml.as_bytes()).unwrap();

        zip.start_file("word/_rels/document.xml.rels", options)
            .unwrap();
        zip.write_all(document_rels.as_bytes()).unwrap();

        zip.start_file("word/charts/chart1.xml", options).unwrap();
        zip.write_all(chart_xml.as_bytes()).unwrap();

        let data = zip.finish().unwrap().into_inner();
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let err = parser
            .parse()
            .expect_err("invalid chart numeric value must surface");

        match err {
            Error::InvalidData(msg) => assert!(
                msg.contains("invalid chart numeric value"),
                "unexpected msg: {msg}"
            ),
            other => panic!("expected InvalidData, got {other:?}"),
        }
    }

    /// A chart is a part of the package its chart relationship names (ECMA-376 Part 1, 21.2):
    /// a relationship of another kind whose type mentions charts, or one pointing outside the
    /// package, names no chart part to read.
    #[test]
    fn test_only_internal_chart_relationships_are_read_as_charts() {
        use std::io::{Cursor, Write};
        use zip::write::SimpleFileOptions;

        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:body>
</w:document>"#;
        let document_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdOut" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="https://example.com/chart1.xml" TargetMode="External"/>
  <Relationship Id="rIdEx" Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="charts/chartEx1.xml"/>
</Relationships>"#;

        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();
        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();
        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(document_xml.as_bytes()).unwrap();
        zip.start_file("word/_rels/document.xml.rels", options)
            .unwrap();
        zip.write_all(document_rels.as_bytes()).unwrap();
        let data = zip.finish().unwrap().into_inner();

        let doc = DocxParser::from_bytes(data).unwrap().parse().unwrap();
        assert!(doc.plain_text().contains("Body"));
    }

    #[test]
    fn test_docx_missing_chart_part_propagates_error() {
        use std::io::{Cursor, Write};
        use zip::write::SimpleFileOptions;

        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <w:body>
    <w:p><w:r><w:drawing>
      <a:graphic><a:graphicData>
        <c:chart r:id="rIdChart"/>
      </a:graphicData></a:graphic>
    </w:drawing></w:r></w:p>
  </w:body>
</w:document>"#;

        let document_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>
</Relationships>"#;

        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(document_xml.as_bytes()).unwrap();

        zip.start_file("word/_rels/document.xml.rels", options)
            .unwrap();
        zip.write_all(document_rels.as_bytes()).unwrap();

        let data = zip.finish().unwrap().into_inner();
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let err = parser
            .parse()
            .expect_err("missing referenced chart part must surface");

        match err {
            Error::MissingComponent(path) => assert_eq!(path, "word/charts/chart1.xml"),
            other => panic!("expected MissingComponent, got {other:?}"),
        }
    }

    #[test]
    fn test_docx_body_mixed_entities_preserve_legitimate_and_malformed() {
        use std::io::Write;

        let mut buf = Vec::new();
        {
            let cursor = std::io::Cursor::new(&mut buf);
            let mut zip = zip::ZipWriter::new(cursor);
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);

            zip.start_file("[Content_Types].xml", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

            zip.start_file("_rels/.rels", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

            zip.start_file("word/document.xml", options).unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>A &amp; B &bogus; C</w:t></w:r></w:p>
  </w:body>
</w:document>"#,
            )
            .unwrap();

            zip.finish().unwrap();
        }

        let mut parser = DocxParser::from_bytes(buf).expect("parser opens");
        let doc = parser.parse().expect("document parses");
        let text = doc.plain_text();
        assert!(
            text.contains("A & B &bogus; C"),
            "expected legitimate entity decoded and malformed preserved; got {text:?}"
        );
        assert!(
            !text.contains("A &amp; B"),
            "legitimate entity must not remain escaped; got {text:?}"
        );
    }

    #[test]
    fn test_docx_ampersand_midword_renders_intact() {
        // Gate-2: under quick-xml 0.40+, "AT&amp;T" splits into runs "AT","&","T".
        // Verify the fragmentation survives full rendering to Markdown — the entity
        // run carries the same style, so it must concatenate with no inserted
        // separator. Assert on rendered Markdown, not just run existence.
        use std::io::Write;

        let mut buf = Vec::new();
        {
            let cursor = std::io::Cursor::new(&mut buf);
            let mut zip = zip::ZipWriter::new(cursor);
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);

            zip.start_file("[Content_Types].xml", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

            zip.start_file("_rels/.rels", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

            zip.start_file("word/document.xml", options).unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>AT&amp;T &lt;tag&gt; R &amp; D &#48;&#x30;</w:t></w:r></w:p>
  </w:body>
</w:document>"#,
            )
            .unwrap();

            zip.finish().unwrap();
        }

        let mut parser = DocxParser::from_bytes(buf).expect("parser opens");
        let doc = parser.parse().expect("document parses");
        let md = crate::render::to_markdown(&doc, &crate::render::RenderOptions::new())
            .expect("renders to markdown");
        // The `<` of the decoded `<tag>` is escaped in Markdown: written bare, a reader takes
        // `<tag>` for an HTML tag and shows nothing.
        assert!(
            md.contains(r"AT&T \<tag> R & D 00"),
            "entity runs must concatenate without inserted separators; got {md:?}"
        );
    }

    #[test]
    fn test_docx_core_metadata_preserves_fragmented_ampersand() {
        // The core.xml metadata loop previously assigned text per Text event, so
        // under quick-xml 0.40+ "Tom &amp; Jerry" (Text/GeneralRef/Text) kept only
        // the last fragment. Verify element-level accumulation preserves the whole.
        use std::io::Write;

        let mut buf = Vec::new();
        {
            let cursor = std::io::Cursor::new(&mut buf);
            let mut zip = zip::ZipWriter::new(cursor);
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);

            zip.start_file("[Content_Types].xml", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

            zip.start_file("_rels/.rels", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

            zip.start_file("docProps/core.xml", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Tom &amp; Jerry &lt;S1&gt;</dc:title>
  <dc:creator>A &amp; B</dc:creator>
</cp:coreProperties>"#).unwrap();

            zip.start_file("word/document.xml", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>"#).unwrap();

            zip.finish().unwrap();
        }

        let mut parser = DocxParser::from_bytes(buf).expect("parser opens");
        let doc = parser.parse().expect("document parses");
        assert_eq!(doc.metadata.title.as_deref(), Some("Tom & Jerry <S1>"));
        assert_eq!(doc.metadata.author.as_deref(), Some("A & B"));
    }

    #[test]
    fn test_vmerge_origin_gets_correct_rowspan() {
        // BUG-2: parse_table must set row_span=2 on the origin cell of a vMerge pair.
        // The parser fix uses col_cursor + vmerge_origins to track this at parse time.
        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:tcPr><w:vMerge w:val="restart"/></w:tcPr>
          <w:p><w:r><w:t>A</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:p><w:r><w:t>B</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tc>
          <w:tcPr><w:vMerge/></w:tcPr>
          <w:p/>
        </w:tc>
        <w:tc>
          <w:p><w:r><w:t>C</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let table = match doc.sections[0].content.first() {
            Some(Block::Table(t)) => t,
            other => panic!("expected Block::Table, got {other:?}"),
        };

        assert_eq!(table.rows.len(), 2, "table should have 2 rows");
        // Row 0: origin cell A (row_span=2) + cell B
        assert_eq!(
            table.rows[0].cells[0].row_span, 2,
            "origin cell must have row_span=2"
        );
        // Row 1: only cell C (continuation cell excluded)
        assert_eq!(
            table.rows[1].cells.len(),
            1,
            "continuation cell must be excluded from row 1"
        );
        assert_eq!(table.rows[1].cells[0].plain_text(), "C");
    }

    #[cfg(not(target_arch = "wasm32"))]
    #[test]
    fn test_docx_streaming_emits_expected_events() {
        // FEAT-2: parse_file_streaming must work for DOCX.
        use crate::streaming::{ParseEvent, SectionStreamOptions};
        use std::ops::ControlFlow;

        let doc_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p><w:r><w:t>Stream me</w:t></w:r></w:p></w:body>
</w:document>"#;

        let data = create_minimal_docx(doc_xml);
        let mut parser = DocxParser::from_bytes(data).unwrap();

        let mut event_log: Vec<&'static str> = Vec::new();
        let mut section_text = String::new();

        parser
            .for_each_section(SectionStreamOptions::default(), |event| {
                match event {
                    ParseEvent::DocumentStart { .. } => event_log.push("start"),
                    ParseEvent::SectionParsed(s) => {
                        event_log.push("section");
                        section_text = s
                            .content
                            .iter()
                            .filter_map(|b| {
                                if let Block::Paragraph(p) = b {
                                    Some(p.plain_text())
                                } else {
                                    None
                                }
                            })
                            .collect::<Vec<_>>()
                            .join(" ");
                    }
                    ParseEvent::DocumentEnd => event_log.push("end"),
                    _ => {}
                }
                ControlFlow::Continue(())
            })
            .unwrap();

        assert_eq!(event_log, ["start", "section", "end"]);
        assert!(
            section_text.contains("Stream me"),
            "section text missing, got: {section_text}"
        );
    }

    fn hf_text(paras: &[Paragraph]) -> String {
        paras
            .iter()
            .map(|p| p.plain_text())
            .collect::<Vec<_>>()
            .join("\n")
    }

    // Bug #3 (verify): text inside a table in a header must be extracted.
    #[test]
    fn header_extracts_table_cell_text() {
        let xml = r#"<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:tbl>
    <w:tr>
      <w:tc><w:p><w:r><w:t>CellLeft</w:t></w:r></w:p></w:tc>
      <w:tc><w:p><w:r><w:t>CellRight</w:t></w:r></w:p></w:tc>
    </w:tr>
  </w:tbl>
</w:hdr>"#;
        let paras = empty_test_parser().parse_header_footer_xml(xml);
        let text = hf_text(&paras);
        assert!(text.contains("CellLeft"), "missing CellLeft, got: {text:?}");
        assert!(
            text.contains("CellRight"),
            "missing CellRight, got: {text:?}"
        );
    }

    // Bug #2 (verify): a text box nested inside a header paragraph must not
    // swallow the surrounding paragraph's own text, and its text must appear.
    #[test]
    fn header_textbox_does_not_swallow_surrounding_text() {
        let xml = r#"<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:r><w:t>AnchorBefore</w:t></w:r>
    <w:r><w:pict><v:shape><v:textbox><w:txbxContent>
      <w:p><w:r><w:t>BoxInside</w:t></w:r></w:p>
    </w:txbxContent></v:textbox></v:shape></w:pict></w:r>
    <w:r><w:t>AnchorAfter</w:t></w:r>
  </w:p>
</w:hdr>"#;
        let paras = empty_test_parser().parse_header_footer_xml(xml);
        let text = hf_text(&paras);
        assert!(
            text.contains("AnchorBefore") && text.contains("AnchorAfter"),
            "anchor text lost, got: {text:?}"
        );
        assert!(
            text.contains("BoxInside"),
            "textbox text lost, got: {text:?}"
        );
    }

    // Baseline: plain header paragraph text still works.
    #[test]
    fn header_extracts_plain_paragraph_text() {
        let xml = r#"<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>PlainHeader</w:t></w:r></w:p>
</w:hdr>"#;
        let paras = empty_test_parser().parse_header_footer_xml(xml);
        assert_eq!(hf_text(&paras), "PlainHeader");
    }

    /// Build a minimal DOCX with a document.xml.rels and arbitrary extra parts
    /// (e.g. header/footer XML parts referenced from the body's sectPr).
    fn create_docx_with_parts(
        document_xml: &str,
        document_rels_xml: &str,
        extra_parts: &[(&str, &str)],
    ) -> Vec<u8> {
        use std::io::{Cursor, Write};
        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#).unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#).unwrap();

        zip.start_file("word/_rels/document.xml.rels", options)
            .unwrap();
        zip.write_all(document_rels_xml.as_bytes()).unwrap();

        zip.start_file("word/document.xml", options).unwrap();
        zip.write_all(document_xml.as_bytes()).unwrap();

        for (path, content) in extra_parts {
            zip.start_file(*path, options).unwrap();
            zip.write_all(content.as_bytes()).unwrap();
        }

        zip.finish().unwrap().into_inner()
    }

    fn section_header_text(section: &crate::model::Section) -> String {
        section
            .header
            .as_deref()
            .unwrap_or(&[])
            .iter()
            .map(|p| p.plain_text())
            .collect::<Vec<_>>()
            .join("\n")
    }

    // Bug #1: header references of every type (default / first / even) must be
    // extracted, not just the "default" one. Previously only `w:type="default"`
    // was captured, silently dropping first-page and even-page header text.
    #[test]
    fn extracts_first_and_even_header_references() {
        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHDef"/>
      <w:headerReference w:type="first" r:id="rIdHFirst"/>
      <w:headerReference w:type="even" r:id="rIdHEven"/>
    </w:sectPr>
  </w:body>
</w:document>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHDef" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdHFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
  <Relationship Id="rIdHEven" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header3.xml"/>
</Relationships>"#;
        let hdr = |text: &str| {
            format!(
                r#"<?xml version="1.0"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:hdr>"#
            )
        };
        let data = create_docx_with_parts(
            document_xml,
            rels,
            &[
                ("word/header1.xml", &hdr("DefaultHeader")),
                ("word/header2.xml", &hdr("FirstPageHeader")),
                ("word/header3.xml", &hdr("EvenPageHeader")),
            ],
        );

        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let text = section_header_text(&doc.sections[0]);

        assert!(
            text.contains("DefaultHeader"),
            "missing default, got: {text:?}"
        );
        assert!(
            text.contains("FirstPageHeader"),
            "missing first-page, got: {text:?}"
        );
        assert!(
            text.contains("EvenPageHeader"),
            "missing even-page, got: {text:?}"
        );
    }

    // Bug: header/footer references inside a *section-break* sectPr (nested in a
    // paragraph's `w:pPr`) were dropped — only the final body-level `w:sectPr`
    // was read. Multi-section documents place each section's header/footer refs
    // in the paragraph-level sectPr that terminates that section, so all but the
    // last section's header/footer text was silently lost.
    #[test]
    fn extracts_header_footer_from_section_break_sectpr() {
        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Section one body</w:t></w:r></w:p>
    <w:p>
      <w:pPr>
        <w:sectPr>
          <w:headerReference w:type="default" r:id="rIdH1"/>
          <w:footerReference w:type="default" r:id="rIdF1"/>
        </w:sectPr>
      </w:pPr>
    </w:p>
    <w:p><w:r><w:t>Section two body</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdH2"/>
    </w:sectPr>
  </w:body>
</w:document>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdF1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdH2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
</Relationships>"#;
        let hdr = |tag: &str, text: &str| {
            format!(
                r#"<?xml version="1.0"?><w:{tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:{tag}>"#
            )
        };
        let data = create_docx_with_parts(
            document_xml,
            rels,
            &[
                ("word/header1.xml", &hdr("hdr", "SectionOneHeader")),
                ("word/footer1.xml", &hdr("ftr", "SectionOneFooter")),
                ("word/header2.xml", &hdr("hdr", "SectionTwoHeader")),
            ],
        );

        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let section = &doc.sections[0];
        let header = section_header_text(section);
        let footer = section
            .footer
            .as_deref()
            .unwrap_or(&[])
            .iter()
            .map(|p| p.plain_text())
            .collect::<Vec<_>>()
            .join("\n");

        assert!(
            header.contains("SectionOneHeader"),
            "section-break header dropped, got: {header:?}"
        );
        assert!(
            header.contains("SectionTwoHeader"),
            "body-level header dropped, got: {header:?}"
        );
        assert!(
            footer.contains("SectionOneFooter"),
            "section-break footer dropped, got: {footer:?}"
        );
    }

    // A header/footer whose text lives in a *nested* table must not lose the
    // inner table's text. The flat header/footer model discards table structure
    // (by design), but every cell's text — at any nesting depth — must survive.
    #[test]
    fn extracts_nested_table_text_in_header() {
        let inner = r#"<?xml version="1.0"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tbl><w:tr><w:tc><w:p><w:r><w:t>OuterCellText</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>InnerCellText</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc></w:tr></w:tbl></w:hdr>"#;
        let paras = empty_test_parser().parse_header_footer_xml(inner);
        let text = hf_text(&paras);
        assert!(
            text.contains("OuterCellText"),
            "outer cell text dropped, got: {text:?}"
        );
        assert!(
            text.contains("InnerCellText"),
            "nested table text dropped, got: {text:?}"
        );
    }

    // A single header referenced by several section types (default + first) must
    // be parsed once, not duplicated.
    #[test]
    fn deduplicates_shared_header_reference() {
        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdShared"/>
      <w:headerReference w:type="first" r:id="rIdShared"/>
    </w:sectPr>
  </w:body>
</w:document>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdShared" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>"#;
        let data = create_docx_with_parts(
            document_xml,
            rels,
            &[(
                "word/header1.xml",
                r#"<?xml version="1.0"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>SharedHeader</w:t></w:r></w:p></w:hdr>"#,
            )],
        );

        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let text = section_header_text(&doc.sections[0]);

        assert_eq!(
            text, "SharedHeader",
            "shared header must appear exactly once"
        );
    }

    // A header's relationship IDs live in its own rels part
    // (word/_rels/header1.xml.rels), independently numbered from the body's.
    // A hyperlink r:id must resolve against the header's rels, not document.xml's
    // — otherwise a colliding rId silently yields the wrong URL.
    #[test]
    fn header_hyperlink_resolves_against_its_own_rels() {
        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHeaderPart"/>
    </w:sectPr>
  </w:body>
</w:document>"#;
        // document.xml.rels: rId1 is a DECOY that points at a body URL.
        let doc_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHeaderPart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://body-url.example/" TargetMode="External"/>
</Relationships>"#;
        let header_xml = r#"<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:hyperlink r:id="rId1"><w:r><w:t>HeaderLink</w:t></w:r></w:hyperlink></w:p>
</w:hdr>"#;
        // header1.xml.rels: the SAME rId1 points at the correct header URL.
        let header_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://header-url.example/" TargetMode="External"/>
</Relationships>"#;

        let data = create_docx_with_parts(
            document_xml,
            doc_rels,
            &[
                ("word/header1.xml", header_xml),
                ("word/_rels/header1.xml.rels", header_rels),
            ],
        );

        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let header = doc.sections[0].header.as_ref().expect("header present");
        let link = header
            .iter()
            .flat_map(|p| p.runs.iter())
            .find_map(|r| r.hyperlink.clone())
            .expect("header hyperlink resolved");

        assert_eq!(
            link, "https://header-url.example/",
            "header hyperlink must resolve against the header's own rels"
        );
    }

    // Header/footer text is auxiliary and must not enter the document heading
    // outline, even when it carries a Heading paragraph style — otherwise it
    // would emit a stray `#` inside the rendered header blockquote and mislead
    // structure-aware consumers.
    #[test]
    fn header_paragraph_is_not_treated_as_a_heading() {
        let document_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdr"/>
    </w:sectPr>
  </w:body>
</w:document>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>"#;
        let styles = r#"<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="Heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>"#;
        let header_xml = r#"<?xml version="1.0"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HeaderTitle</w:t></w:r></w:p>
</w:hdr>"#;
        let data = create_docx_with_parts(
            document_xml,
            rels,
            &[
                ("word/styles.xml", styles),
                ("word/header1.xml", header_xml),
            ],
        );

        let mut parser = DocxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let header = doc.sections[0].header.as_ref().expect("header present");

        assert_eq!(header[0].plain_text(), "HeaderTitle");
        assert!(
            !header[0].heading.is_heading(),
            "header paragraph must not be a document heading, got {:?}",
            header[0].heading
        );
    }
}
