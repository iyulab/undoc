//! Markdown renderer implementation.

use std::collections::HashMap;
use std::ops::Range;

use crate::detect::FormatType;
use crate::error::Result;
use crate::model::{
    Block, Cell, CellAlignment, Document, HeadingLevel, Paragraph, RevisionType, Table, TextRun,
};

use super::heading_analyzer::{HeadingAnalyzer, HeadingDecision};
use super::options::{RenderOptions, RevisionHandling, SectionMarkerStyle};
use unparser_shared::markdown::{self, emphasis_span};

/// Map of resource IDs to their filenames
type ResourceMap = HashMap<String, String>;

/// Convert a Document to Markdown.
pub fn to_markdown(doc: &Document, options: &RenderOptions) -> Result<String> {
    let doc = &*doc.as_rendered(options.include_hidden);
    // If heading analysis is enabled, use the analyzer
    if let Some(ref config) = options.heading_config {
        return to_markdown_with_analyzer(doc, options, config);
    }

    // Standard rendering without sophisticated heading analysis
    to_markdown_standard(doc, options)
}

/// Render a single section to Markdown.
///
/// This is the streaming counterpart to [`to_markdown`]: it renders one
/// section at a time without requiring a full `Document`. Heading analysis
/// is not available on this path (requires all sections); heading levels come
/// from `section.content` directly.
///
/// `section_index` is the place of the section in the document, and `follows` says whether
/// another section was written before it, which a separator keeps apart. The two differ where
/// the first sections are hidden: a hidden sheet or slide gives an empty string, unless
/// `options.include_hidden` is set.
///
/// `resource_map` maps resource IDs to filenames (e.g., `"rId1" → "image1.png"`).
/// In the streaming path, supply the `image_map` from [`crate::ParseEvent::DocumentStart`].
pub fn render_section_to_string(
    section: &crate::model::Section,
    section_index: usize,
    follows: bool,
    doc_format: crate::detect::FormatType,
    options: &RenderOptions,
    resource_map: &HashMap<String, String>,
) -> String {
    let section = section.as_rendered(options.include_hidden);
    let mut output = String::new();
    if !section.visibility.is_visible() {
        return output;
    }
    render_section_impl(
        &section,
        section_index,
        follows,
        doc_format,
        options,
        resource_map,
        &mut output,
    );
    output
}

/// Build a map from resource IDs to their suggested filenames.
fn build_resource_map(doc: &Document) -> ResourceMap {
    doc.resources
        .iter()
        .map(|(id, resource)| (id.clone(), resource.suggested_filename(id)))
        .collect()
}

/// Render header or footer paragraphs as a blockquote with italic label.
fn render_header_footer(
    label: &str,
    paragraphs: &[Paragraph],
    options: &RenderOptions,
    resource_map: &ResourceMap,
    output: &mut String,
) {
    let texts: Vec<String> = paragraphs
        .iter()
        .map(|p| render_paragraph(p, options, None, resource_map))
        .filter(|t| !t.is_empty())
        .collect();
    if !texts.is_empty() {
        output.push_str(&format!("> *{}: {}*\n\n", label, texts.join(" | ")));
    }
}

/// Get image path from resource ID, resolving to actual filename if available. The path is
/// raw; [`markdown::image`] writes it as a destination.
fn resolve_image_path(resource_id: &str, resource_map: &ResourceMap, prefix: &str) -> String {
    let filename = resource_map
        .get(resource_id)
        .cloned()
        .unwrap_or_else(|| resource_id.to_string());
    format!("{}{}", prefix, filename)
}

/// Build a section boundary marker comment for PPTX slides or XLSX sheets.
///
/// Returns an empty string when markers are disabled or the format is DOCX.
fn section_marker(
    format: FormatType,
    style: SectionMarkerStyle,
    idx: usize,
    name: Option<&str>,
) -> String {
    if style == SectionMarkerStyle::None {
        return String::new();
    }
    let n = idx + 1;
    match format {
        FormatType::Pptx | FormatType::Ppt => match name.filter(|s| !s.is_empty()) {
            Some(name) => format!("<!-- slide {}: {} -->", n, name),
            None => format!("<!-- slide {} -->", n),
        },
        FormatType::Xlsx | FormatType::Xls => match name.filter(|s| !s.is_empty()) {
            Some(name) => format!("<!-- sheet {}: {} -->", n, name),
            None => format!("<!-- sheet {} -->", n),
        },
        FormatType::Docx | FormatType::Doc => String::new(),
    }
}

/// Core per-section render, shared by the batch and streaming paths. `follows` says whether
/// another section is written before this one.
fn render_section_impl(
    section: &crate::model::Section,
    section_index: usize,
    follows: bool,
    doc_format: FormatType,
    options: &RenderOptions,
    resource_map: &ResourceMap,
    output: &mut String,
) {
    let marker = section_marker(
        doc_format,
        options.section_markers,
        section_index,
        section.name.as_deref(),
    );
    if !marker.is_empty() {
        output.push_str(&marker);
        output.push_str("\n\n");
    }

    if let Some(ref name) = section.name {
        if follows {
            output.push_str("\n---\n\n");
        }
        output.push_str(&format!("## {}\n\n", name));
    }

    if options.include_headers_footers {
        if let Some(ref header) = section.header {
            render_header_footer("Header", header, options, resource_map, output);
        }
    }

    let mut in_block = 0usize;
    let mut open_items = OpenItems::default();
    for (block_idx, block) in section.content.iter().enumerate() {
        if in_block > 0 {
            in_block -= 1;
            continue;
        }
        let written = output.len();
        match block {
            Block::Paragraph(para) if para.code_block => {
                let (code, blocks) = render_code_block(&section.content[block_idx..], options);
                push_code_block(output, &code, options);
                in_block = blocks - 1;
            }
            Block::Paragraph(para) => {
                let md = render_paragraph_in(para, options, None, resource_map, &mut open_items);
                if !md.is_empty() || options.include_empty_paragraphs {
                    output.push_str(&md);
                    let in_list = is_in_list(para);
                    let tight = in_list && next_block_continues_list(&section.content, block_idx);
                    if tight {
                        output.push('\n');
                    } else if options.paragraph_spacing {
                        output.push_str("\n\n");
                    } else {
                        output.push('\n');
                    }
                }
            }
            Block::Table(table) => {
                push_caption(output, table);
                output.push_str(&render_table(table, options, resource_map));
                output.push_str("\n\n");
            }
            Block::Note {
                label,
                content,
                comment,
            } => {
                output.push_str(&render_note(
                    label,
                    content,
                    comment.as_ref(),
                    options,
                    resource_map,
                ));
            }
            Block::PageBreak => {
                if options.emit_page_breaks {
                    push_thematic_break(output);
                }
            }
            Block::SectionBreak => {
                push_thematic_break(output);
            }
            Block::Image {
                resource_id,
                alt_text,
                ..
            } => {
                if options.include_images {
                    let alt = alt_text.as_deref().unwrap_or("image");
                    let path =
                        resolve_image_path(resource_id, resource_map, &options.image_path_prefix);
                    output.push_str(&markdown::image(alt, &path, false));
                    output.push_str("\n\n");
                }
            }
        }
        if output.len() != written && !is_list_item(block) {
            open_items.close_all();
        }
    }

    if options.include_headers_footers {
        if let Some(ref footer) = section.footer {
            render_header_footer("Footer", footer, options, resource_map, output);
        }
    }

    if let Some(ref notes) = section.notes {
        if !notes.is_empty() {
            output.push_str("\n> **Notes:**\n");
            for note in notes {
                let text = render_paragraph(note, options, None, resource_map);
                if !text.is_empty() {
                    output.push_str(&format!("> {}\n", text));
                }
            }
            output.push('\n');
        }
    }
    render_slide_comments(section, options, output);
}

/// The comments on a slide, one list item each: `> - Reviewer: Which Friday?`.
fn render_slide_comments(
    section: &crate::model::Section,
    options: &RenderOptions,
    output: &mut String,
) {
    if section.comments.is_empty() || !options.include_comments {
        return;
    }
    output.push_str("\n> **Comments:**\n>\n");
    for comment in &section.comments {
        let line = comment.line();
        if options.escape_special_chars {
            output.push_str(&format!("> - {}\n", escape_markdown(&line, false)));
        } else {
            output.push_str(&format!("> - {line}\n"));
        }
    }
    output.push('\n');
}

/// The sections to render, with their place in the document.
fn shown_sections(doc: &Document) -> impl Iterator<Item = (usize, &crate::model::Section)> {
    doc.sections
        .iter()
        .enumerate()
        .filter(|(_, section)| section.visibility.is_visible())
}

/// Standard markdown conversion (without heading analyzer).
fn to_markdown_standard(doc: &Document, options: &RenderOptions) -> Result<String> {
    let mut output = String::new();
    let resource_map = build_resource_map(doc);

    if options.include_frontmatter {
        output.push_str(&render_frontmatter(doc));
    }

    for (n, (i, section)) in shown_sections(doc).enumerate() {
        render_section_impl(
            section,
            i,
            n > 0,
            doc.format,
            options,
            &resource_map,
            &mut output,
        );
    }

    Ok(finalize(output, options))
}

/// Finish a rendered document: apply the configured cleanup, if any.
///
/// `RenderOptions::cleanup == None` means no post-processing, and nothing here may quietly
/// contradict that. Blank-line collapsing used to run unconditionally on the grounds that it
/// is lossless under CommonMark. That holds for the *rendered* result, but not for the
/// Markdown itself: a consumer diffing the output, citing it by line number, or chunking it
/// for retrieval sees different text. Collapsing is part of cleanup's whitespace
/// normalization now, which is also what makes Markdown and text output agree.
///
/// Trimming the document's own ends stays unconditional — those blank lines are the
/// renderer's scaffolding between sections, not content it was given.
fn finalize(output: String, options: &RenderOptions) -> String {
    let processed = match options.cleanup {
        Some(ref cleanup) => super::cleanup::clean_text(&output, cleanup),
        None => output,
    };

    let trimmed = processed.trim().to_string();

    #[cfg(feature = "refine")]
    let trimmed = match options.refine {
        Some(ref refine_options) => unparser_shared::refine::refine(&trimmed, refine_options),
        None => trimmed,
    };

    trimmed
}

/// Convert a Document to Markdown with sophisticated heading analysis.
fn to_markdown_with_analyzer(
    doc: &Document,
    options: &RenderOptions,
    config: &super::heading_analyzer::HeadingConfig,
) -> Result<String> {
    // Run two-pass heading analysis
    let mut analyzer = HeadingAnalyzer::new(config.clone());
    let decisions = analyzer.analyze(doc);

    let mut output = String::new();
    let resource_map = build_resource_map(doc);

    // Add frontmatter if requested
    if options.include_frontmatter {
        output.push_str(&render_frontmatter(doc));
    }

    // Render each section with pre-computed heading decisions
    for (n, (section_idx, section)) in shown_sections(doc).enumerate() {
        // Section boundary marker (PPTX/XLSX only, opt-in)
        let marker = section_marker(
            doc.format,
            options.section_markers,
            section_idx,
            section.name.as_deref(),
        );
        if !marker.is_empty() {
            output.push_str(&marker);
            output.push_str("\n\n");
        }

        // Add section name as heading if present
        if let Some(ref name) = section.name {
            if n > 0 {
                output.push_str("\n---\n\n");
            }
            output.push_str(&format!("## {}\n\n", name));
        }

        // Render header if present (DOCX)
        if options.include_headers_footers {
            if let Some(ref header) = section.header {
                render_header_footer("Header", header, options, &resource_map, &mut output);
            }
        }

        // Get decisions for this section
        let section_decisions = decisions.get(section_idx);

        // Track paragraph index within section (only count Paragraph blocks)
        let mut para_idx = 0;

        // Render content blocks
        let mut in_block = 0usize;
        let mut open_items = OpenItems::default();
        for (block_idx, block) in section.content.iter().enumerate() {
            if in_block > 0 {
                in_block -= 1;
                continue;
            }
            let written = output.len();
            match block {
                Block::Paragraph(para) if para.code_block => {
                    let (code, blocks) = render_code_block(&section.content[block_idx..], options);
                    push_code_block(&mut output, &code, options);
                    in_block = blocks - 1;
                    para_idx += blocks;
                }
                Block::Paragraph(para) => {
                    // Get the pre-computed decision for this paragraph
                    let decision = section_decisions.and_then(|d| d.get(para_idx)).copied();
                    let md = render_paragraph_in(
                        para,
                        options,
                        decision,
                        &resource_map,
                        &mut open_items,
                    );

                    if !md.is_empty() || options.include_empty_paragraphs {
                        output.push_str(&md);
                        let in_list = is_in_list(para);
                        let tight =
                            in_list && next_block_continues_list(&section.content, block_idx);
                        if tight {
                            output.push('\n');
                        } else if options.paragraph_spacing {
                            output.push_str("\n\n");
                        } else {
                            output.push('\n');
                        }
                    }

                    para_idx += 1;
                }
                Block::Table(table) => {
                    push_caption(&mut output, table);
                    output.push_str(&render_table(table, options, &resource_map));
                    output.push_str("\n\n");
                }
                Block::Note {
                    label,
                    content,
                    comment,
                } => {
                    output.push_str(&render_note(
                        label,
                        content,
                        comment.as_ref(),
                        options,
                        &resource_map,
                    ));
                }
                Block::PageBreak => {
                    if options.emit_page_breaks {
                        push_thematic_break(&mut output);
                    }
                }
                Block::SectionBreak => {
                    push_thematic_break(&mut output);
                }
                Block::Image {
                    resource_id,
                    alt_text,
                    ..
                } => {
                    if options.include_images {
                        let alt = alt_text.as_deref().unwrap_or("image");
                        let path = resolve_image_path(
                            resource_id,
                            &resource_map,
                            &options.image_path_prefix,
                        );
                        output.push_str(&markdown::image(alt, &path, false));
                        output.push_str("\n\n");
                    }
                }
            }
            if output.len() != written && !is_list_item(block) {
                open_items.close_all();
            }
        }

        // Render footer if present (DOCX)
        if options.include_headers_footers {
            if let Some(ref footer) = section.footer {
                render_header_footer("Footer", footer, options, &resource_map, &mut output);
            }
        }

        // Render notes if present (for PPTX)
        if let Some(ref notes) = section.notes {
            if !notes.is_empty() {
                output.push_str("\n> **Notes:**\n");
                for note in notes {
                    // Notes don't use heading analysis
                    let text = render_paragraph(note, options, None, &resource_map);
                    if !text.is_empty() {
                        output.push_str(&format!("> {}\n", text));
                    }
                }
                output.push('\n');
            }
        }
        render_slide_comments(section, options, &mut output);
    }

    Ok(finalize(output, options))
}

/// Render YAML frontmatter from document metadata.
fn render_frontmatter(doc: &Document) -> String {
    let mut fm = String::from("---\n");
    let meta = &doc.metadata;

    // Document format (docx / xlsx / pptx)
    fm.push_str(&format!("format: {}\n", doc.format.extension()));

    // Core metadata
    if let Some(ref title) = meta.title {
        fm.push_str(&format!("title: \"{}\"\n", escape_yaml(title)));
    }
    if let Some(ref author) = meta.author {
        fm.push_str(&format!("author: \"{}\"\n", escape_yaml(author)));
    }
    if let Some(ref subject) = meta.subject {
        fm.push_str(&format!("subject: \"{}\"\n", escape_yaml(subject)));
    }

    // Dates
    if let Some(ref created) = meta.created {
        fm.push_str(&format!("created: \"{}\"\n", created));
    }
    if let Some(ref modified) = meta.modified {
        fm.push_str(&format!("modified: \"{}\"\n", modified));
    }

    // Document statistics
    if let Some(page_count) = meta.page_count {
        // Use appropriate label based on document type (inferred from section names)
        let label = if doc
            .sections
            .first()
            .and_then(|s| s.name.as_ref())
            .is_some_and(|n| n.starts_with("Slide"))
        {
            "slides"
        } else if doc
            .sections
            .first()
            .and_then(|s| s.name.as_ref())
            .is_some_and(|n| n.starts_with("Sheet"))
        {
            "sheets"
        } else {
            "pages"
        };
        fm.push_str(&format!("{}: {}\n", label, page_count));
    }
    if let Some(word_count) = meta.word_count {
        fm.push_str(&format!("words: {}\n", word_count));
    }

    // Keywords as YAML list
    if !meta.keywords.is_empty() {
        fm.push_str("keywords:\n");
        for keyword in &meta.keywords {
            fm.push_str(&format!("  - \"{}\"\n", escape_yaml(keyword)));
        }
    }

    // Application info
    if let Some(ref app) = meta.application {
        fm.push_str(&format!("application: \"{}\"\n", escape_yaml(app)));
    }

    fm.push_str("---\n\n");
    fm
}

/// Escape special characters in YAML strings.
fn escape_yaml(s: &str) -> String {
    s.replace('\\', "\\\\").replace('"', "\\\"")
}

/// The list items still open at the point the renderer has reached, as (level, the column
/// their content starts at).
///
/// A nested item belongs to the item above it only if it is indented to that item's
/// content column -- the parent's indentation plus the width of its marker, `1. ` three,
/// `10. ` four, `- ` two (CommonMark 0.31, 5.2). A fixed indentation per level is right
/// under one marker width and wrong under the others.
#[derive(Debug, Default)]
struct OpenItems(Vec<(u8, usize)>);

impl OpenItems {
    /// Open an item at `level` whose marker is `marker_width` columns wide; returns the
    /// indentation to write it at. An item nests under the nearest open item of a lower
    /// level; with none, it is written at the margin.
    fn open(&mut self, level: u8, marker_width: usize) -> usize {
        while self.0.last().is_some_and(|&(open, _)| open >= level) {
            self.0.pop();
        }
        let indent = self.0.last().map_or(0, |&(_, column)| column);
        self.0.push((level, indent + marker_width));
        indent
    }

    /// Something other than a list item was written: the list has ended.
    fn close_all(&mut self) {
        self.0.clear();
    }
}

/// Render a paragraph to Markdown, on its own: not inside a list that earlier paragraphs
/// opened.
///
/// If `heading_decision` is provided (from HeadingAnalyzer), it takes precedence
/// over the simple heading detection logic.
fn render_paragraph(
    para: &Paragraph,
    options: &RenderOptions,
    heading_decision: Option<HeadingDecision>,
    resource_map: &ResourceMap,
) -> String {
    render_paragraph_in(
        para,
        options,
        heading_decision,
        resource_map,
        &mut OpenItems::default(),
    )
}

/// Render a paragraph to Markdown after the list items `open_items` holds.
fn render_paragraph_in(
    para: &Paragraph,
    options: &RenderOptions,
    heading_decision: Option<HeadingDecision>,
    resource_map: &ResourceMap,
    open_items: &mut OpenItems,
) -> String {
    let mut output = String::new();

    // Merge adjacent runs with the same style to avoid issues like:
    // **시** **험** **합** -> **시험합**
    let merged_para = para.with_merged_runs();

    // Handle heading based on decision or fallback to simple logic
    let effective_heading: Option<HeadingLevel> = if let Some(decision) = heading_decision {
        // Use analyzer's decision
        match decision {
            HeadingDecision::Explicit(level) | HeadingDecision::Inferred(level) => Some(level),
            HeadingDecision::Demoted | HeadingDecision::None => None,
        }
    } else {
        // No analyzer: the explicit heading style decides, under the same exclusion the
        // analyzer applies to it.
        if merged_para.heading.is_heading() {
            let plain_text = merged_para.plain_text();
            if !super::heading_analyzer::explicit_heading_misused(plain_text.trim()) {
                let level = merged_para.heading.level().min(options.max_heading_level);
                Some(HeadingLevel::from_number(level))
            } else {
                None
            }
        } else {
            None
        }
    };

    // A list item is a heading only by its style, not by how it looks.
    let effective_heading =
        effective_heading.filter(|_| merged_para.list_info.is_none() || is_marked_heading(para));

    // Apply heading formatting if determined
    if let Some(level) = effective_heading {
        let capped_level = level.level().min(options.max_heading_level);
        if capped_level > 0 {
            output.push_str(&"#".repeat(capped_level as usize));
            output.push(' ');
        }
        // The number of a heading is part of what it says (`제1장 총칙`); a bullet is not.
        if let Some(marker) = merged_para.list_info.as_ref().and_then(number_as_shown) {
            output.push_str(&marker);
            output.push(' ');
        }
    } else if let Some(ref list_info) = merged_para.list_info {
        let marker = match list_info.list_type {
            crate::model::ListType::Bullet => format!("{} ", options.list_marker),
            crate::model::ListType::Numbered => format!("{}. ", list_info.number.unwrap_or(1)),
            crate::model::ListType::None => String::new(),
        };
        let indent = open_items.open(list_info.level, marker.chars().count());
        output.push_str(&" ".repeat(indent));
        output.push_str(&marker);
    }

    // Decide whether the heading text is uniformly emphasized (a styling
    // artifact). Partial emphasis stays untouched.
    let suppress_heading_emphasis = effective_heading.is_some()
        && options.strip_redundant_emphasis_in_headings
        && all_runs_uniformly_bold(&merged_para);

    // The runs carry their own whitespace (`xml:space="preserve"`), so they are written
    // side by side: a word split across two styles is still one word.
    let run_ctx = RunContext {
        in_table_cell: false,
        suppress_emphasis: suppress_heading_emphasis,
    };
    let body_start = output.len();
    // A heading is one line: a hard break, or the thematic break of a page, written inside it
    // would end the heading after its first line. Its breaks are spaces, as without the options.
    let heading_options;
    let run_options = if effective_heading.is_some()
        && (options.preserve_line_breaks || options.emit_page_breaks)
    {
        heading_options = RenderOptions {
            preserve_line_breaks: false,
            emit_page_breaks: false,
            ..options.clone()
        };
        &heading_options
    } else {
        options
    };
    let mut page_breaks = render_runs(&merged_para.runs, run_options, run_ctx, &mut output);
    // Markdown has no paragraph indentation: a first line opening with a tab or four
    // spaces is an indented code block, so a paragraph indented with a tab stop would
    // come out as code. The indentation carries no text, so it is dropped — from a line
    // with text after it only: a paragraph of nothing but spaces is the document's own
    // spacing, kept as it is, and cannot open a code block.
    let rest = output[body_start..].trim_start_matches([' ', '\t']);
    if !rest.is_empty() {
        let indent = output.len() - body_start - rest.len();
        output.replace_range(body_start..body_start + indent, "");
        for marker in &mut page_breaks {
            *marker = marker.start - indent..marker.end - indent;
        }
    }
    // The paragraph's own markers -- a heading's `#`, a list item's -- are written above; text
    // that merely starts like one (`1. `, `* `, `# ` in a paragraph Word does not number or
    // style) is the document's text and stays text. A heading's content opens no block.
    if options.escape_special_chars && effective_heading.is_none() {
        // Each piece between the thematic breaks of page breaks opens a block of its own; the
        // breaks themselves are written as they are.
        let mut body = String::new();
        let mut at = body_start;
        for marker in &page_breaks {
            body.push_str(&markdown::escape_block_starts(&output[at..marker.start]));
            body.push_str(&output[marker.clone()]);
            at = marker.end;
        }
        body.push_str(&markdown::escape_block_starts(&output[at..]));
        output.replace_range(body_start.., &body);
    }

    // Render inline images
    for image in para.images.iter().filter(|_| options.include_images) {
        if !output.is_empty() {
            output.push('\n');
        }
        let alt = image.alt_text.as_deref().unwrap_or("image");
        let path = resolve_image_path(&image.resource_id, resource_map, &options.image_path_prefix);
        output.push_str(&markdown::image(alt, &path, false));
    }

    output
}

/// The text of a code paragraph: its runs as written, a line or page break as a new line.
/// Tracked changes are shown or hidden as they are elsewhere.
fn code_text(para: &Paragraph, options: &RenderOptions) -> String {
    let mut text = String::new();
    for run in &para.runs {
        if options.shows_run(run) {
            text.push_str(&run.text);
        }
        if ends_a_line(run) {
            text.push('\n');
        }
    }
    text
}

/// The consecutive code paragraphs that open `blocks` as one fenced block, and how many
/// blocks they are. Blank lines at either end are not part of it; paragraphs with no text at
/// all give an empty string.
fn render_code_block(blocks: &[Block], options: &RenderOptions) -> (String, usize) {
    let lines: Vec<String> = blocks
        .iter()
        .map_while(|block| match block {
            Block::Paragraph(para) if para.code_block => Some(code_text(para, options)),
            _ => None,
        })
        .collect();
    let count = lines.len();
    let text = lines.join("\n");
    let lines: Vec<&str> = text.split('\n').collect();
    let blank = |line: &&str| line.trim().is_empty();
    let Some(first) = lines.iter().position(|line| !blank(line)) else {
        return (String::new(), count);
    };
    let last = lines.iter().rposition(|line| !blank(line)).unwrap_or(first);
    let body = lines[first..=last].join("\n");
    // A fence one backtick longer than any run inside cannot be closed by the code.
    let longest = body.split(|c| c != '`').map(str::len).max().unwrap_or(0);
    let fence = "`".repeat(longest.max(2) + 1);
    (format!("{fence}\n{body}\n{fence}"), count)
}

/// Append a code block, on lines of its own.
fn push_code_block(output: &mut String, code: &str, options: &RenderOptions) {
    if code.is_empty() {
        return;
    }
    if !output.is_empty() && !output.ends_with('\n') {
        output.push('\n');
    }
    output.push_str(code);
    output.push_str(if options.paragraph_spacing {
        "\n\n"
    } else {
        "\n"
    });
}

/// True when the block is a list paragraph (not a code block a list paragraph opens, nor a
/// heading).
fn is_list_item(block: &Block) -> bool {
    matches!(block, Block::Paragraph(p) if is_in_list(p) && !p.code_block)
}

/// Whether a paragraph renders as an item of a list.
fn is_in_list(para: &Paragraph) -> bool {
    para.list_info.is_some() && !is_marked_heading(para)
}

/// Whether a paragraph with a number or a bullet is a heading for all that: its style says so,
/// and its text does not read as a list item or a passage set in a heading style.
fn is_marked_heading(para: &Paragraph) -> bool {
    para.list_info.is_some()
        && para.heading.is_heading()
        && !super::heading_analyzer::explicit_heading_misused(para.plain_text().trim())
}

/// The number of a numbered item as the document shows it; `None` for a bullet.
fn number_as_shown(list_info: &crate::model::ListInfo) -> Option<String> {
    (list_info.list_type == crate::model::ListType::Numbered).then(|| {
        list_info
            .marker_text
            .clone()
            .unwrap_or_else(|| format!("{}.", list_info.number.unwrap_or(1)))
    })
}

/// True when the next block is another list paragraph — used to decide
/// whether the separator after the current list item should be tight
/// (`\n`) or loose (`\n\n`).
fn next_block_continues_list(blocks: &[Block], idx: usize) -> bool {
    matches!(
        blocks.get(idx + 1),
        Some(Block::Paragraph(p)) if is_in_list(p)
    )
}

/// True when every non-empty run in the paragraph carries `bold`. This
/// signals that the bold is a styling artifact (e.g. a Heading style with a
/// blanket `<w:b/>` run property), not author-applied emphasis on a slice.
fn all_runs_uniformly_bold(para: &Paragraph) -> bool {
    let mut saw_text = false;
    for run in &para.runs {
        if run.text.trim().is_empty() {
            continue;
        }
        saw_text = true;
        if !run.style.bold {
            return false;
        }
    }
    saw_text
}

/// Context flags passed to [`render_run`].
#[derive(Debug, Clone, Copy, Default)]
struct RunContext {
    /// True when rendering inside a markdown table cell (`|` must be escaped).
    in_table_cell: bool,
    /// True when surrounding container (heading, header cell) is uniformly
    /// emphasized — bold/italic on individual runs is treated as a styling
    /// artifact and stripped.
    suppress_emphasis: bool,
}

/// Append a thematic break, separated from what precedes it by exactly one blank line.
///
/// A block-level element cannot see what came before it, so prepending a newline
/// unconditionally is a guess — and when the previous paragraph already ended with a blank
/// line, that guess produced a run of three newlines which a later pass had to collapse.
/// Normalizing the separator here means nothing downstream has to repair it.
fn push_thematic_break(output: &mut String) {
    while output.ends_with('\n') {
        output.pop();
    }
    if !output.is_empty() {
        output.push_str("\n\n");
    }
    output.push_str("---\n\n");
}

/// Whether the run ends a line or a page, whatever the options make of it.
fn ends_a_line(run: &TextRun) -> bool {
    run.line_break || run.page_break
}

/// Write `runs` one after another onto `out`.
///
/// The runs carry their own whitespace (`xml:space="preserve"`), so they are written side by
/// side: a word split across two styles is still one word. A break is the exception. It ends a
/// line, so the words on either side of it are two words, and when the options ask for no marker
/// ([`break_marker`] is empty) a Markdown paragraph has a space there -- the one a reflowed line
/// ends with. Writing nothing fused them (`Zero<w:br/>Charlie` read `ZeroCharlie`). The space is
/// written once the next text arrives, so a break that ends the paragraph, or sits against a
/// space already there, adds none -- and a break in a run that rendered nothing still counts.
/// Returns where the thematic breaks of emitted page breaks stand in `out`, which the caller
/// must not escape as text.
fn render_runs(
    runs: &[TextRun],
    options: &RenderOptions,
    ctx: RunContext,
    out: &mut String,
) -> Vec<Range<usize>> {
    let start = out.len();
    let mut apart = false;
    let mut page_breaks = Vec::new();
    for (i, run) in runs.iter().enumerate() {
        let after = runs.get(i + 1).and_then(|next| next.text.chars().next());
        let text = render_run(run, options, ctx, out.chars().next_back(), after);
        if apart && !text.is_empty() {
            let touching = out.len() > start
                && !out.ends_with(char::is_whitespace)
                && !text.starts_with(char::is_whitespace);
            if touching {
                out.push(' ');
            }
            apart = false;
        }
        out.push_str(&text);
        if run.page_break && options.emit_page_breaks {
            // The marker ends the run's text; it is structure, not text to be escaped.
            page_breaks.push(out.len() - PAGE_BREAK_MARKER.len()..out.len());
        }
        if ends_a_line(run) && break_marker(run, options).is_empty() {
            apart = true;
        }
    }
    page_breaks
}

/// A page break written inside a paragraph: a thematic break between two blocks.
const PAGE_BREAK_MARKER: &str = "\n\n---\n\n";

/// The break marker a run ends with, if the options ask for it.
///
/// A page break wins over a line break, and both are suffixes: they follow whatever the run
/// rendered, including a run that rendered nothing at all.
fn break_marker(run: &TextRun, options: &RenderOptions) -> &'static str {
    if run.page_break && options.emit_page_breaks {
        PAGE_BREAK_MARKER
    } else if run.line_break && options.preserve_line_breaks {
        "  \n"
    } else {
        ""
    }
}

/// A note label as a GFM footnote label: whitespace and the characters that would end or
/// break the label (`[`, `]`, `\`, `^`) become `-`. Labels the parsers give (`1`, `e2`) pass
/// through; a reference and its definition map the same label to the same text.
fn footnote_label(label: &str) -> String {
    label
        .chars()
        .map(|c| match c {
            '[' | ']' | '\\' | '^' => '-',
            c if c.is_whitespace() => '-',
            c => c,
        })
        .collect()
}

/// A footnote definition, `[^label]: text`: the first paragraph follows the label, each later
/// one is indented four spaces after a blank line, which keeps it inside the definition.
/// A note with no text writes nothing. A comment's text follows who wrote it.
fn render_note(
    label: &str,
    content: &[Paragraph],
    comment: Option<&crate::model::Comment>,
    options: &RenderOptions,
    resource_map: &ResourceMap,
) -> String {
    if comment.is_some() && !options.include_comments {
        return String::new();
    }
    let paragraphs: Vec<String> = content
        .iter()
        .map(|para| render_paragraph(para, options, None, resource_map))
        .filter(|md| !md.trim().is_empty())
        .collect();
    if paragraphs.is_empty() {
        return String::new();
    }
    let mut out = format!("[^{}]: ", footnote_label(label));
    if let Some(comment) = comment {
        let lead = comment.lead();
        if options.escape_special_chars {
            out.push_str(&escape_markdown(&lead, false));
        } else {
            out.push_str(&lead);
        }
    }
    for (i, md) in paragraphs.iter().enumerate() {
        if i > 0 {
            out.push_str("\n\n");
        }
        for (j, line) in md.lines().enumerate() {
            if j > 0 {
                out.push('\n');
            }
            if (i > 0 || j > 0) && !line.is_empty() {
                out.push_str("    ");
            }
            out.push_str(line);
        }
    }
    out.push_str("\n\n");
    out
}

/// Render one run. `before` is the last character already written and `after` the first
/// one the next run will write — what the run's emphasis delimiters land between.
fn render_run(
    run: &TextRun,
    options: &RenderOptions,
    ctx: RunContext,
    before: Option<char>,
    after: Option<char>,
) -> String {
    if !options.shows_run(run) {
        // Hidden text still yields its break marker, if any.
        return break_marker(run, options).to_string();
    }

    if let Some(label) = &run.note {
        return format!("[^{}]{}", footnote_label(label), break_marker(run, options));
    }

    let effective_bold = run.style.bold && !ctx.suppress_emphasis;
    let effective_italic = run.style.italic && !ctx.suppress_emphasis;
    let delimited = effective_bold || effective_italic || run.style.strikethrough;
    let html_wrapped = run.style.superscript || run.style.subscript || run.style.underline;
    // Whether the outermost markup is a `*`/`~~` delimiter that lands against this run's
    // neighbours. Inside a tag or a link's brackets it lands against `>`/`[` instead, which
    // CommonMark always accepts.
    let outer_delimiter = match (&run.revision, &options.revision_handling) {
        (RevisionType::Deleted, RevisionHandling::ShowMarkup) => true,
        (RevisionType::Inserted, RevisionHandling::ShowMarkup) => false,
        _ => delimited && !html_wrapped && run.hyperlink.is_none(),
    };
    // Whitespace follows a run that ends a line, whether the break is written as a marker or
    // as the space `render_runs` adds.
    let after = if ends_a_line(run) { Some('\n') } else { after };

    // OOXML stores the whitespace around a word in the runs themselves — often in a run of
    // its own, or flagged with `xml:space="preserve"`. That whitespace sits *between* runs,
    // not inside the markup wrapping this one: `[label ](url)` puts the space inside the
    // link, and `**bold **` is not emphasis at all, because CommonMark refuses a closing
    // delimiter preceded by whitespace. Punctuation that touches a neighbouring word stays
    // outside a delimiter for the same reason (`32*, s*` is not emphasis either).
    let span = if outer_delimiter {
        emphasis_span(&run.text, before, after)
    } else {
        emphasis_span(&run.text, None, None)
    };
    // A run with nothing to say — empty, whitespace only, or punctuation between words —
    // gets no markup: emphasis or a link wrapped around nothing produces delimiters with no
    // content between them. Its text is still emitted, because it separates its neighbours.
    let Some(span) = span else {
        // A code span has no flanking rule: code that is nothing but punctuation — `()`, `->`
        // — is still code. Only the whitespace around it stays outside.
        let code = run.text.trim();
        if run.style.code && !code.is_empty() {
            let start = run.text.len() - run.text.trim_start().len();
            return format!(
                "{}{}{}{}",
                &run.text[..start],
                markdown::code_span(code, ctx.in_table_cell),
                &run.text[start + code.len()..],
                break_marker(run, options)
            );
        }
        let text = if options.escape_special_chars {
            escape_markdown(&run.text, ctx.in_table_cell)
        } else {
            run.text.clone()
        };
        return format!("{text}{}", break_marker(run, options));
    };
    let escape = |s: &str| {
        if options.escape_special_chars {
            escape_markdown(s, ctx.in_table_cell)
        } else {
            s.to_string()
        }
    };
    let leading = escape(&run.text[..span.start]);
    let trailing = escape(&run.text[span.end..]);
    // Apply formatting, innermost first. Code is written raw — nothing is escaped inside a code
    // span, a backslash there is printed — and fenced instead. Emphasis goes inside any HTML
    // tag, where its delimiters touch `>` and `<` rather than the neighbouring text.
    let mut text = if run.style.code {
        markdown::code_span(&run.text[span], ctx.in_table_cell)
    } else {
        escape(&run.text[span])
    };
    if run.style.strikethrough {
        text = format!("~~{}~~", text);
    }
    if effective_bold && effective_italic {
        text = format!("***{}***", text);
    } else if effective_bold {
        text = format!("**{}**", text);
    } else if effective_italic {
        text = format!("*{}*", text);
    }
    if run.style.superscript {
        text = format!("<sup>{}</sup>", text);
    }
    if run.style.subscript {
        text = format!("<sub>{}</sub>", text);
    }
    if run.style.underline {
        text = format!("<u>{}</u>", text);
    }

    // Handle hyperlinks. The link keeps its brackets whatever `escape_special_chars` says:
    // that option is about how text looks, not about where the link ends.
    if let Some(ref url) = run.hyperlink {
        text = markdown::link(&text, url, None, ctx.in_table_cell);
    }

    // Apply revision markup for ShowMarkup mode
    match (&run.revision, &options.revision_handling) {
        (RevisionType::Deleted, RevisionHandling::ShowMarkup) => {
            // Show deleted text with strikethrough
            text = format!("~~{}~~", text);
        }
        (RevisionType::Inserted, RevisionHandling::ShowMarkup) => {
            // Show inserted text with underline markers (using HTML since Markdown lacks insert markup)
            text = format!("<ins>{}</ins>", text);
        }
        _ => {}
    }

    format!("{leading}{text}{trailing}{}", break_marker(run, options))
}

/// Escape Markdown special characters.
///
/// Context-aware escaping - only escapes when the character could actually
/// trigger markdown formatting.
///
/// - `\` - always escape (escape character)
/// - `` ` `` - always escape (inline code)
/// - `[`, `]` - always escape: text written `[x](y)` would be a link, and a line opening
///   `[x]: y` a link reference definition, which is not printed at all. Footnote references
///   and definitions are written by the renderer from the model, not carried in the text.
/// - `|` - escape only inside table cells (where it is the column delimiter).
///   In regular paragraphs `|` is just a literal character.
/// - `*` - escape unless it stands between two spaces (`a * b`): any other `*` is
///   flanking (CommonMark §6.2) and may open or close emphasis -- `*word*`, `a*b*c`.
/// - `_` - same as `*`, **plus** an extra rule: CommonMark forbids intra-word
///   `_` from opening or closing emphasis, so identifiers like `snake_case`
///   are left intact.
/// - `<` where it can open inline HTML or an autolink, and `&` where it starts a character
///   reference -- through `unparser_shared::markdown::escape_html_syntax`.
///
/// Characters NOT escaped (only special in specific contexts):
/// - `()`, `{}` - only special after a link's `]`, which is always escaped
/// - `#` - only special at start of line (headings)
/// - `+`, `-` - only special at start of line (lists) or `---` (rules)
/// - `!` - only special before `[` (images)
/// - `.` - only special in ordered lists at line start (e.g., "1.")
fn escape_markdown(s: &str, in_table_cell: bool) -> String {
    let mut result = String::with_capacity(s.len());
    let chars: Vec<char> = s.chars().collect();
    // A cell's text is a whole inline context: its `*` and `_` are escaped only when some of
    // them could pair into emphasis (`x*y*z`), not the stars of `0.039***`.
    let cell_pairs = |d: char| markdown::emphasis_can_pair(s, d);

    for (i, &c) in chars.iter().enumerate() {
        match c {
            '\\' | '`' | '[' | ']' => {
                result.push('\\');
                result.push(c);
            }
            '|' => {
                if in_table_cell {
                    result.push('\\');
                }
                result.push(c);
            }
            '*' | '_' => {
                let prev = if i > 0 { Some(chars[i - 1]) } else { None };
                let next = chars.get(i + 1).copied();

                // CommonMark §6.2: a delimiter opens or closes emphasis when it is left- or
                // right-flanking. With whitespace on both sides it is neither, and can pair
                // with nothing. Anything else -- after a space and before a word (`_foo`),
                // between words (`a*b`), next to punctuation -- may pair with a delimiter
                // elsewhere on the line, so it is escaped. The ends of `s` are not
                // whitespace: the text written next to it is not known here.
                let spaced =
                    prev.is_some_and(char::is_whitespace) && next.is_some_and(char::is_whitespace);

                // Underscore-only rule: CommonMark disallows intra-word `_`
                // from opening/closing emphasis, so identifiers like
                // `YESUNG_OMS_backup` never need escaping.
                let intra_word_underscore = c == '_'
                    && prev.is_some_and(|p| p.is_alphanumeric())
                    && next.is_some_and(|n| n.is_alphanumeric());

                let literal = if in_table_cell {
                    !cell_pairs(c)
                } else {
                    spaced || intra_word_underscore
                };
                if literal {
                    result.push(c);
                } else {
                    result.push('\\');
                    result.push(c);
                }
            }
            _ => result.push(c),
        }
    }
    markdown::escape_html_syntax(&result)
}

/// Render a table cell's content with formatting preserved.
/// Multiple paragraphs are joined with `<br>` for inline display.
///
/// Note: Nested tables are NOT rendered here to avoid content duplication.
/// The nested_tables field contains tables that are already structurally
/// separate from cell.content. Rendering both would cause duplication
/// in documents where Word places the same content in both locations.
fn render_cell_content(
    cell: &crate::model::Cell,
    options: &RenderOptions,
    resource_map: &ResourceMap,
    is_header_cell: bool,
) -> String {
    let mut parts = Vec::new();

    // A comment follows the cell's text in italics.
    let commented;
    let content = match cell.comment.as_ref().filter(|_| options.include_comments) {
        Some(comment) => {
            let mut content = cell.content.clone();
            if content.is_empty() {
                content.push(Paragraph::new());
            }
            content[0].runs.push(TextRun::styled(
                crate::model::comment_as_shown(comment),
                crate::model::TextStyle::italic(),
            ));
            commented = content;
            &commented
        }
        None => &cell.content,
    };

    for para in content {
        // Merge adjacent runs with same style (like render_paragraph does)
        let merged_para = para.with_merged_runs();
        let mut para_text = String::new();

        // Suppress uniform bold inside a header cell so the markdown header
        // row doesn't end up like `| **Field** |` when the docx applied a
        // blanket bold to every header cell.
        let suppress_emphasis = is_header_cell
            && options.strip_redundant_emphasis_in_headings
            && all_runs_uniformly_bold(&merged_para);
        let ctx = RunContext {
            in_table_cell: true,
            suppress_emphasis,
        };

        // A cell is one line: its text is flattened, and a thematic break in it would be
        // three hyphens among the words. A page break there is a space, as a heading's is.
        let cell_options;
        let run_options = if options.emit_page_breaks {
            cell_options = RenderOptions {
                emit_page_breaks: false,
                ..options.clone()
            };
            &cell_options
        } else {
            options
        };
        if para.code_block {
            // A cell cannot hold a fenced block: each line of code is a code span.
            para_text = markdown::code_span(&code_text(para, options), true);
        } else {
            render_runs(&merged_para.runs, run_options, ctx, &mut para_text);
        }

        // A list item keeps its marker: a cell cannot hold a Markdown list, so the marker is
        // written as the item's first characters, as the text of a cell's list is read.
        if !para_text.is_empty() {
            if let Some(list_info) = &merged_para.list_info {
                match list_info.list_type {
                    crate::model::ListType::Bullet => {
                        para_text.insert_str(0, &format!("{} ", options.list_marker));
                    }
                    crate::model::ListType::Numbered => {
                        let marker = number_as_shown(list_info).unwrap_or_default();
                        para_text.insert_str(0, &format!("{marker} "));
                    }
                    crate::model::ListType::None => {}
                }
            }
            parts.push(para_text);
        }

        // Render inline images from paragraph (like render_paragraph does)
        for image in para.images.iter().filter(|_| options.include_images) {
            let alt = image.alt_text.as_deref().unwrap_or("image");
            let path =
                resolve_image_path(&image.resource_id, resource_map, &options.image_path_prefix);
            parts.push(markdown::image(alt, &path, true));
        }
    }

    // NOTE: nested_tables are intentionally NOT rendered here.
    // They are extracted as separate Table blocks during parsing and should
    // be rendered independently to preserve structure and avoid duplication.
    // See: render_nested_tables_as_blocks() for proper nested table rendering.

    // Join paragraphs with <br> for markdown table cells
    let text = parts.join("<br>");
    let text = if options.preserve_line_breaks {
        text.replace("  \n", "<br>")
    } else {
        text
    };

    // Only replace line breaks - pipes are already escaped by escape_markdown
    // in render_run. Bare CR is treated as a line break too: a leaked CR
    // splits the pipe-table row in most Markdown renderers.
    text.replace("\r\n", "\n").replace(['\n', '\r'], " ")
}

/// Effective alignment for a cell.
///
/// Word stores cell alignment two places: directly on the cell
/// (`<w:tcPr>/<w:jc>`) and on the cell's paragraphs (`<w:pPr>/<w:jc>`).
/// Authors normally set only the latter, so when the explicit cell
/// alignment is `Left` (the default) we fall back to the first paragraph's
/// alignment to recover the visual intent.
fn effective_cell_alignment(cell: &crate::model::Cell) -> CellAlignment {
    if cell.alignment != CellAlignment::Left {
        return cell.alignment;
    }
    if let Some(para) = cell.content.first() {
        return match para.alignment {
            crate::model::TextAlignment::Center => CellAlignment::Center,
            crate::model::TextAlignment::Right => CellAlignment::Right,
            _ => CellAlignment::Left,
        };
    }
    CellAlignment::Left
}

/// Get column alignments from the first data row (or first row if no data rows).
/// Returns a vector of alignments for each column.
/// Column alignments for the separator row, read off the laid-out grid.
///
/// Taken from the grid rather than from a row's cell list so that a cell's alignment
/// lands on the column it actually occupies: a vertical merge from an earlier row
/// shifts a row's cells rightward, and counting cells would put every alignment after
/// it one column early.
fn get_column_alignments(
    table: &Table,
    grid: &[Vec<Option<&Cell>>],
    col_count: usize,
) -> Vec<CellAlignment> {
    // Prefer the first data row (non-header); fall back to the first row.
    let source = table.rows.iter().position(|r| !r.is_header).unwrap_or(0);

    let mut alignments = vec![CellAlignment::Left; col_count];
    if let Some(slots) = grid.get(source) {
        for (col, slot) in slots.iter().enumerate().take(col_count) {
            if let Some(cell) = slot {
                alignments[col] = effective_cell_alignment(cell);
            }
        }
        // A column covered by a merge takes the alignment of the cell covering it —
        // otherwise a centred merged cell gets a left-aligned tail.
        let mut carried = CellAlignment::Left;
        for (col, slot) in slots.iter().enumerate().take(col_count) {
            match slot {
                Some(cell) => carried = effective_cell_alignment(cell),
                None => alignments[col] = carried,
            }
        }
    }

    alignments
}

/// If `table` is a single-row, single-column table whose content is fully
/// emphasized (every non-empty run is bold), render it as a blockquote
/// callout: `> **...**`. Returns `None` when the heuristic does not apply.
fn render_callout_blockquote(
    table: &Table,
    options: &RenderOptions,
    resource_map: &ResourceMap,
) -> Option<String> {
    if table.rows.len() != 1 {
        return None;
    }
    let row = &table.rows[0];
    if row.cells.len() != 1 {
        return None;
    }
    let cell = &row.cells[0];
    if cell.content.is_empty() || cell.comment.is_some() {
        return None;
    }
    let all_bold = cell.content.iter().all(|p| {
        p.runs
            .iter()
            .all(|r| r.text.trim().is_empty() || r.style.bold)
    });
    let any_text = cell
        .content
        .iter()
        .any(|p| p.runs.iter().any(|r| !r.text.trim().is_empty()));
    if !(all_bold && any_text) {
        return None;
    }

    // Render the cell with bold suppressed, then prefix every line with `> `.
    let inner = render_cell_content(cell, options, resource_map, true);
    let inner = inner.replace("<br>", "\n");
    let mut out = String::new();
    for line in inner.lines() {
        if line.trim().is_empty() {
            out.push_str(">\n");
        } else {
            out.push_str("> **");
            out.push_str(line.trim());
            out.push_str("**\n");
        }
    }
    Some(out)
}

/// Render a table to Markdown, then each table nested in its cells as a block of its own.
///
/// Markdown has no table inside a table cell, so the cell holds its own text and a nested
/// table follows the one that holds it -- however that one is written (pipes, HTML or a
/// callout quote), and depth first.
fn render_table(table: &Table, options: &RenderOptions, resource_map: &ResourceMap) -> String {
    let mut output = render_table_without_nested(table, options, resource_map);
    for row in &table.rows {
        for cell in &row.cells {
            for nested in &cell.nested_tables {
                // A blank line ends the holder's block, an HTML one included.
                if !output.ends_with('\n') {
                    output.push('\n');
                }
                output.push('\n');
                output.push_str(&render_table(nested, options, resource_map));
            }
        }
    }
    output
}

/// Write a table's caption as a paragraph of its own.
fn push_caption(output: &mut String, table: &Table) {
    if let Some(caption) = table.caption_line() {
        output.push_str(&escape_markdown(&caption, false));
        output.push_str("\n\n");
    }
}

/// Render a table to Markdown without the tables nested in its cells.
fn render_table_without_nested(
    table: &Table,
    options: &RenderOptions,
    resource_map: &ResourceMap,
) -> String {
    if table.is_empty() {
        return String::new();
    }

    // Optional: a 1×1 emphasized table is almost always a callout box,
    // not tabular data. Render it as a blockquote when the user opts in.
    if options.callout_blockquote {
        if let Some(quote) = render_callout_blockquote(table, options, resource_map) {
            return quote;
        }
    }

    // Check if we need HTML fallback
    if table.has_merged_cells() && matches!(options.table_fallback, super::TableFallback::Html) {
        return render_table_html(table, options);
    }

    let mut output = String::new();

    // Merges are placed on a flat grid first. Markdown has no colspan/rowspan, so a
    // merged cell must be anchored at the column it starts in with the columns it
    // covers left empty — otherwise the row is narrower than the table and every
    // value in it shifts out from under its heading.
    let grid = super::grid::lay_out(table);
    let col_count = grid.first().map_or(0, Vec::len);
    if col_count == 0 {
        return String::new();
    }
    // `Repeat` writes a merged cell into each column it covers; the alignments still come
    // from where the cells start.
    let filled;
    let written = match options.table_fallback {
        super::TableFallback::Repeat => {
            filled = super::grid::lay_out_filled(table);
            &filled
        }
        _ => &grid,
    };

    for (i, slots) in written.iter().enumerate() {
        output.push('|');

        // The first row is always rendered as a header row in markdown,
        // regardless of `row.is_header`. Treat it as a header cell for
        // emphasis-suppression purposes too.
        let is_header_row = i == 0 || table.rows[i].is_header;
        for slot in slots {
            match slot {
                Some(cell) => {
                    let text = render_cell_content(cell, options, resource_map, is_header_row);
                    output.push_str(&format!(" {} |", text));
                }
                // A column covered by a merge, or one this row does not reach.
                None => output.push_str("  |"),
            }
        }
        output.push('\n');

        // Add separator after first row (markdown tables always need header separator)
        // In markdown, the first row is always treated as header regardless of source formatting
        if i == 0 {
            output.push('|');
            // Collect alignments from cells, filling with Left for missing columns
            let alignments = get_column_alignments(table, &grid, col_count);
            for alignment in &alignments {
                let separator = match alignment {
                    CellAlignment::Center => " :---: |",
                    CellAlignment::Right => " ---: |",
                    CellAlignment::Left => " --- |",
                };
                output.push_str(separator);
            }
            output.push('\n');
        }
    }

    output
}

/// Render a table as HTML (for complex layouts).
fn render_table_html(table: &Table, options: &RenderOptions) -> String {
    let mut html = String::from("<table>\n");

    for row in &table.rows {
        html.push_str("  <tr>\n");
        for cell in &row.cells {
            let tag = if cell.is_header || row.is_header {
                "th"
            } else {
                "td"
            };
            let mut attrs = String::new();
            if cell.col_span > 1 {
                attrs.push_str(&format!(" colspan=\"{}\"", cell.col_span));
            }
            if cell.row_span > 1 {
                attrs.push_str(&format!(" rowspan=\"{}\"", cell.row_span));
            }
            let text = escape_html(&without_blank_lines(&options.cell_text(cell)));
            html.push_str(&format!("    <{}{}>{}</{}>\n", tag, attrs, text, tag));
        }
        html.push_str("  </tr>\n");
    }

    html.push_str("</table>");
    html
}

/// `text` without its blank lines, which would end the HTML of a table in Markdown: the rest of
/// it would be read as Markdown again.
fn without_blank_lines(text: &str) -> String {
    let lines: Vec<&str> = text.lines().filter(|l| !l.trim().is_empty()).collect();
    lines.join("\n")
}

fn escape_html(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::detect::FormatType;
    use crate::model::{Cell, HeadingLevel, RevisionType, Row, Section, TextStyle};
    use crate::render::options::SectionMarkerStyle;

    fn two_section_doc(format: FormatType, names: [&str; 2]) -> Document {
        let mut doc = Document::new();
        doc.format = format;
        let mut s0 = Section::new(0);
        s0.name = Some(names[0].to_string());
        let mut s1 = Section::new(1);
        s1.name = Some(names[1].to_string());
        doc.sections.push(s0);
        doc.sections.push(s1);
        doc
    }

    #[test]
    fn test_pptx_section_markers_comment() {
        let doc = two_section_doc(FormatType::Pptx, ["Introduction", "Conclusion"]);
        let opts = RenderOptions::new().with_section_markers(SectionMarkerStyle::Comment);
        let md = to_markdown(&doc, &opts).unwrap();
        assert!(
            md.contains("<!-- slide 1: Introduction -->"),
            "slide 1 marker missing\n{}",
            md
        );
        assert!(
            md.contains("<!-- slide 2: Conclusion -->"),
            "slide 2 marker missing\n{}",
            md
        );
    }

    #[test]
    fn test_pptx_section_markers_default_off() {
        let doc = two_section_doc(FormatType::Pptx, ["Introduction", "Conclusion"]);
        let opts = RenderOptions::new();
        let md = to_markdown(&doc, &opts).unwrap();
        assert!(
            !md.contains("<!-- slide"),
            "markers must be absent by default\n{}",
            md
        );
    }

    #[test]
    fn test_xlsx_section_markers_comment() {
        let doc = two_section_doc(FormatType::Xlsx, ["Revenue", "Costs"]);
        let opts = RenderOptions::new().with_section_markers(SectionMarkerStyle::Comment);
        let md = to_markdown(&doc, &opts).unwrap();
        assert!(
            md.contains("<!-- sheet 1: Revenue -->"),
            "sheet 1 marker missing\n{}",
            md
        );
        assert!(
            md.contains("<!-- sheet 2: Costs -->"),
            "sheet 2 marker missing\n{}",
            md
        );
    }

    #[test]
    fn test_docx_section_markers_never_emitted() {
        let doc = two_section_doc(FormatType::Docx, ["Chapter 1", "Chapter 2"]);
        let opts = RenderOptions::new().with_section_markers(SectionMarkerStyle::Comment);
        let md = to_markdown(&doc, &opts).unwrap();
        assert!(!md.contains("<!-- "), "DOCX must not emit markers\n{}", md);
    }

    #[test]
    fn test_pptx_nameless_section_marker() {
        let mut doc = Document::new();
        doc.format = FormatType::Pptx;
        let mut s = Section::new(0);
        s.name = None;
        doc.sections.push(s);
        let opts = RenderOptions::new().with_section_markers(SectionMarkerStyle::Comment);
        let md = to_markdown(&doc, &opts).unwrap();
        assert!(
            md.contains("<!-- slide 1 -->"),
            "nameless slide must use number-only marker\n{}",
            md
        );
    }

    /// Helper to create an empty resource map for tests
    fn empty_resource_map() -> ResourceMap {
        HashMap::new()
    }

    #[test]
    fn test_basic_paragraph() {
        let para = Paragraph::with_text("Hello, World!");
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        // Most punctuation is NOT escaped - only special in specific contexts
        // Only `\`, `` ` ``, `*`, `_`, `|` are always escaped
        assert_eq!(md, "Hello, World!");
    }

    #[test]
    fn test_heading() {
        let para = Paragraph::heading(HeadingLevel::H2, "Title");
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert_eq!(md, "## Title");
    }

    /// A paragraph Word does not number or style whose text starts like a list item, a heading
    /// or a quote stays a paragraph: the marker is escaped. A list item's own marker and a
    /// heading's are written as markers; text after them is escaped the same way.
    #[test]
    fn text_that_starts_like_a_block_marker_stays_text() {
        let options = RenderOptions::default();
        let render =
            |para: &Paragraph| render_paragraph(para, &options, None, &empty_resource_map());
        for (text, md) in [
            ("* 주: 별표로 시작하는 문장", "\\* 주: 별표로 시작하는 문장"),
            ("1. 번호로 시작하는 문장", "1\\. 번호로 시작하는 문장"),
            ("# 해시로 시작하는 문장", "\\# 해시로 시작하는 문장"),
            ("> 인용처럼 보이는 문장", "\\> 인용처럼 보이는 문장"),
            ("- 대시로 시작하는 문장", "\\- 대시로 시작하는 문장"),
        ] {
            assert_eq!(render(&Paragraph::with_text(text)), md, "{text}");
        }

        let mut item = Paragraph::with_text("1. inside an item");
        item.list_info = Some(crate::model::ListInfo {
            list_type: crate::model::ListType::Bullet,
            level: 0,
            number: None,
            marker_image: None,
            marker_text: None,
        });
        assert_eq!(render(&item), "- 1\\. inside an item");

        let heading = Paragraph::heading(HeadingLevel::H2, "1. Introduction");
        assert_eq!(render(&heading), "## 1. Introduction");

        let raw = RenderOptions {
            escape_special_chars: false,
            ..RenderOptions::default()
        };
        let md = render_paragraph(
            &Paragraph::with_text("# raw"),
            &raw,
            None,
            &empty_resource_map(),
        );
        assert_eq!(md, "# raw");
    }

    fn render_runs(runs: Vec<TextRun>) -> String {
        let mut para = Paragraph::new();
        para.runs = runs;
        render_paragraph(
            &para,
            &RenderOptions::default(),
            None,
            &empty_resource_map(),
        )
    }

    fn code(text: &str) -> TextRun {
        TextRun::styled(
            text,
            TextStyle {
                code: true,
                ..TextStyle::default()
            },
        )
    }

    #[test]
    fn a_note_of_several_paragraphs_stays_one_definition() {
        let content = vec![
            Paragraph::with_text("First."),
            Paragraph::with_text("Second."),
        ];
        let md = render_note(
            "e2",
            &content,
            None,
            &RenderOptions::default(),
            &HashMap::new(),
        );
        assert_eq!(md, "[^e2]: First.\n\n    Second.\n\n");
        // A label the GFM syntax cannot carry is mapped, the same way for its reference.
        assert_eq!(footnote_label("a b]"), "a-b-");
        let reference = render_runs(vec![TextRun::note_reference("a b]")]);
        assert_eq!(reference, "[^a-b-]");
        // An empty note writes nothing rather than a definition with no text.
        assert_eq!(
            render_note(
                "1",
                &[Paragraph::new()],
                None,
                &RenderOptions::default(),
                &HashMap::new()
            ),
            ""
        );
    }

    #[test]
    fn a_code_run_is_written_raw_inside_its_fence() {
        // Nothing is escaped inside a code span: a backslash there is printed, so `C:\dir`
        // escaped would read back as `C:\\dir`, and `\`` would not keep a backtick inside.
        assert_eq!(
            render_runs(vec![TextRun::plain("Path "), code(r"C:\dir")]),
            r"Path `C:\dir`"
        );
        assert_eq!(render_runs(vec![code("a`b")]), "``a`b``");
    }

    #[test]
    fn code_that_is_only_punctuation_is_still_code() {
        // Emphasis cannot wrap a run of punctuation between words, but a code span has no
        // flanking rule — the run used to lose its code formatting.
        assert_eq!(
            render_runs(vec![
                TextRun::plain("call"),
                code("()"),
                TextRun::plain(" now")
            ]),
            "call`()` now"
        );
    }

    #[test]
    fn test_runs_are_written_side_by_side() {
        // The runs carry their own whitespace; a word split across two styles is one word.
        let sub = TextStyle {
            subscript: true,
            ..TextStyle::default()
        };
        let md = render_runs(vec![
            TextRun::plain("H"),
            TextRun::styled("2", sub),
            TextRun::plain("O and Hel"),
            TextRun::styled("lo", TextStyle::bold()),
            TextRun::plain(" world"),
        ]);
        assert_eq!(md, "H<sub>2</sub>O and Hel**lo** world");
    }

    #[test]
    fn test_punctuation_against_a_word_stays_outside_the_markers() {
        let md = render_runs(vec![
            TextRun::plain("n = 32"),
            TextRun::styled(", s", TextStyle::italic()),
            TextRun::plain(" = 48"),
            TextRun::styled(",", TextStyle::italic()),
            TextRun::plain(" and"),
        ]);
        assert_eq!(md, "n = 32, *s* = 48, and");
    }

    #[test]
    fn test_emphasis_goes_inside_a_superscript_tag() {
        let mut bold_sup = TextStyle::bold();
        bold_sup.superscript = true;
        let md = render_runs(vec![TextRun::plain("x"), TextRun::styled("2", bold_sup)]);
        assert_eq!(md, "x<sup>**2**</sup>");
    }

    #[test]
    fn test_formatted_text() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun::styled("bold", TextStyle::bold()));
        para.runs.push(TextRun::plain(" and "));
        para.runs
            .push(TextRun::styled("italic", TextStyle::italic()));

        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert!(md.contains("**bold**"));
        assert!(md.contains("*italic*"));
    }

    #[test]
    fn test_hyperlink() {
        let mut para = Paragraph::new();
        para.runs
            .push(TextRun::link("click here", "https://example.com"));

        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert!(md.contains("[click here](https://example.com)"));
    }

    #[test]
    fn test_hyperlink_destination_with_a_space_is_angle_wrapped() {
        // A bare `(dest with space)` is not valid CommonMark syntax at all --
        // pulldown-cmark never produces a Link event for it, so a consumer sees the
        // brackets as literal text instead of a link.
        let mut para = Paragraph::new();
        para.runs.push(TextRun::link("doc", "my folder/file.docx"));

        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert!(
            md.contains("[doc](<my folder/file.docx>)"),
            "destination not angle-wrapped: {md:?}"
        );
    }

    /// A bare destination ends at an unbalanced `)`: `[doc](notes).txt)` links to `notes`.
    #[test]
    fn test_hyperlink_destination_with_an_unbalanced_parenthesis_is_angle_wrapped() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun::link("doc", "notes).txt"));
        let md = render_paragraph(
            &para,
            &RenderOptions::default(),
            None,
            &empty_resource_map(),
        );
        assert!(md.contains("[doc](<notes).txt>)"), "{md:?}");
    }

    #[test]
    fn test_hyperlink_destination_with_angle_brackets_is_backslash_escaped() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun::link("doc", "a<b>c d"));

        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert!(
            md.contains("[doc](<a\\<b\\>c d>)"),
            "angle brackets not backslash-escaped: {md:?}"
        );
    }

    /// A `]` in the link text ends the link early unless it is escaped — and that holds with
    /// `escape_special_chars` off, which is about how text looks, not where a link ends.
    #[test]
    fn test_hyperlink_text_with_brackets_stays_one_link() {
        let mut para = Paragraph::new();
        para.runs
            .push(TextRun::link("see [3] or ]", "https://example.com"));
        for escape_special_chars in [true, false] {
            let options = RenderOptions {
                escape_special_chars,
                ..RenderOptions::default()
            };
            let md = render_paragraph(&para, &options, None, &empty_resource_map());
            assert!(
                md.contains(r"[see \[3\] or \]](https://example.com)"),
                "escape_special_chars={escape_special_chars}: {md:?}"
            );
        }
    }

    /// `RenderOptions::default()` leaves `refine` off — the last line of
    /// defense protecting deployed consumers. A backslash-separated
    /// hyperlink path is exactly the kind of value `unparser_shared::refine`'s link
    /// normalization pass would touch, so its survival here proves refine
    /// did not run.
    #[cfg(feature = "refine")]
    #[test]
    fn test_refine_off_by_default_leaves_backslash_link_paths_untouched() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        let mut para = Paragraph::new();
        para.runs
            .push(TextRun::link("doc", "sub\\folder\\file.docx"));
        section.add_block(Block::Paragraph(para));
        doc.sections.push(section);

        let options = RenderOptions::default();
        assert!(options.refine.is_none());

        let md = to_markdown(&doc, &options).unwrap();
        assert!(
            md.contains("sub\\folder\\file.docx"),
            "refine must not run when RenderOptions::default() leaves it off: {md:?}"
        );
    }

    /// `finalize()` wires `RenderOptions.refine` into `unparser_shared::refine::refine`
    /// after cleanup — this exercises that wiring end to end, not
    /// the refine pass's own logic (that's `unparser-shared`'s test suite).
    #[cfg(feature = "refine")]
    #[test]
    fn test_refine_on_normalizes_backslash_link_paths() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        let mut para = Paragraph::new();
        para.runs
            .push(TextRun::link("doc", "sub\\folder\\file.docx"));
        section.add_block(Block::Paragraph(para));
        doc.sections.push(section);

        let options = RenderOptions::default().with_refine();
        let md = to_markdown(&doc, &options).unwrap();

        assert!(
            md.contains("sub/folder/file.docx"),
            "refine should normalize backslashes to forward slashes: {md:?}"
        );
        assert!(!md.contains('\\'), "no backslash should remain: {md:?}");
    }

    /// A paragraph indented with a tab stop (or spaces) is not a code block: CommonMark reads
    /// a first line opening with a tab or four spaces as indented code, and the indentation
    /// is layout the Markdown cannot carry anyway.
    #[test]
    fn test_paragraph_indentation_is_not_an_indented_code_block() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("\tGBP - £"));
        section.add_paragraph(Paragraph::with_text("      six spaces"));
        section.add_paragraph(Paragraph::heading(HeadingLevel::H1, "\tMolière"));
        doc.add_section(section);

        let md = to_markdown(&doc, &RenderOptions::default()).unwrap();
        assert!(
            md.contains("\nGBP - £") || md.starts_with("GBP - £"),
            "{md:?}"
        );
        assert!(md.contains("\nsix spaces"), "{md:?}");
        assert!(md.contains("# Molière"), "{md:?}");
        assert!(!md.contains('\t'), "{md:?}");
    }

    #[test]
    fn test_simple_table() {
        let mut table = Table::new();
        let mut header = Row::header(vec![Cell::header("A"), Cell::header("B")]);
        header.is_header = true;
        table.add_row(header);
        table.add_row(Row {
            cells: vec![Cell::with_text("1"), Cell::with_text("2")],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default();
        let md = render_table(&table, &options, &empty_resource_map());
        assert!(md.contains("| A | B |"));
        assert!(md.contains("| --- | --- |"));
        assert!(md.contains("| 1 | 2 |"));
    }

    #[test]
    fn test_cell_runs_are_written_side_by_side_with_emphasis_off_punctuation() {
        let mut para = Paragraph::new();
        para.runs = vec![
            TextRun::plain("Hel"),
            TextRun::styled("lo", TextStyle::bold()),
            TextRun::plain(" 32"),
            TextRun::styled(", s", TextStyle::italic()),
        ];
        let mut cell = Cell::with_text("");
        cell.content = vec![para];
        let mut table = Table::new();
        table.add_row(Row::header(vec![Cell::header("A")]));
        table.add_row(Row {
            cells: vec![cell],
            is_header: false,
            ..Default::default()
        });
        let md = render_table(&table, &RenderOptions::default(), &empty_resource_map());
        assert!(md.contains("| Hel**lo** 32, *s* |"), "{md}");
    }

    #[test]
    fn test_document_to_markdown() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::heading(HeadingLevel::H1, "Test Document"));
        section.add_paragraph(Paragraph::with_text("This is a test."));
        doc.add_section(section);

        let options = RenderOptions::default();
        let md = to_markdown(&doc, &options).unwrap();
        assert!(md.contains("# Test Document"));
        // Period is NOT escaped (only special in ordered list context)
        assert!(md.contains("This is a test."));
    }

    #[test]
    fn test_escape_pipe_only_in_table_cells() {
        // Outside a table cell, `|` is just a literal character.
        assert_eq!(
            escape_markdown("v1.0 | 2026-04-27", false),
            "v1.0 | 2026-04-27"
        );
        // Inside a table cell, `|` must be escaped to avoid breaking columns.
        assert_eq!(escape_markdown("a | b", true), "a \\| b");
        // A cell is a whole inline context: stars that cannot pair stay as they are.
        assert_eq!(escape_markdown("0.039***", true), "0.039***");
        assert_eq!(escape_markdown("x*y*z", true), r"x\*y\*z");
    }

    #[test]
    fn test_escape_intra_word_underscore_not_escaped() {
        // CommonMark forbids intra-word `_` from triggering emphasis, so
        // identifiers like `snake_case` should pass through verbatim.
        assert_eq!(
            escape_markdown("YESUNG_OMS_backup_2026", false),
            "YESUNG_OMS_backup_2026"
        );
        assert_eq!(escape_markdown("in_house", false), "in_house");
        // Word-boundary `_` (next to whitespace) still needs escaping when it
        // could open an emphasis run: written bare, `a _foo_ b` is `a *foo* b`.
        assert_eq!(escape_markdown("a _foo_ b", false), r"a \_foo\_ b");
    }

    /// A delimiter that flanks a word may open or close emphasis, whatever is before it;
    /// only one with a space on each side pairs with nothing.
    #[test]
    fn test_escape_star_that_can_flank_is_escaped() {
        assert_eq!(escape_markdown("say *hi* now", false), r"say \*hi\* now");
        assert_eq!(escape_markdown("(*) note", false), r"(\*) note");
        assert_eq!(escape_markdown("a * b", false), "a * b");
    }

    #[test]
    fn test_escape_backslash_and_backtick_always() {
        assert_eq!(escape_markdown("a`b\\c", false), "a\\`b\\\\c");
    }

    #[test]
    fn test_escape_star_intra_word_still_escaped() {
        // Unlike `_`, intra-word `*` *can* trigger emphasis, so it stays
        // escaped to be safe.
        assert_eq!(escape_markdown("foo*bar*baz", false), "foo\\*bar\\*baz");
    }

    #[test]
    fn test_heading_strips_uniform_bold_artifact() {
        // A heading whose every run is bold (Word's typical "Heading" style)
        // should not render as `# **text**` — the bold is a styling artifact.
        let mut para = Paragraph::heading(HeadingLevel::H1, "");
        para.runs.push(TextRun::styled("Title", TextStyle::bold()));
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert_eq!(md, "# Title", "heading bold should be stripped, got {md:?}");
    }

    #[test]
    fn test_heading_preserves_partial_bold_intent() {
        // If only part of the heading is bold, that's author intent — keep it.
        let mut para = Paragraph::heading(HeadingLevel::H2, "");
        para.runs.push(TextRun::plain("Section 2: "));
        para.runs
            .push(TextRun::styled("Required", TextStyle::bold()));
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert!(
            md.contains("**Required**"),
            "partial bold must be preserved, got {md:?}"
        );
        assert!(md.starts_with("## "));
    }

    #[test]
    fn test_cell_alignment_falls_back_to_paragraph_alignment() {
        use crate::model::TextAlignment;
        let mut table = Table::new();
        // Header row (Left default).
        table.add_row(Row::header(vec![
            Cell::header("L"),
            Cell::header("C"),
            Cell::header("R"),
        ]));
        // Data row: paragraphs carry alignment, cells do not.
        let mut data_row = Row {
            cells: vec![
                Cell::with_text("left-text"),
                Cell::with_text("center-text"),
                Cell::with_text("right-text"),
            ],
            is_header: false,
            ..Default::default()
        };
        data_row.cells[1].content[0].alignment = TextAlignment::Center;
        data_row.cells[2].content[0].alignment = TextAlignment::Right;
        table.add_row(data_row);

        let md = render_table(&table, &RenderOptions::default(), &empty_resource_map());
        assert!(md.contains("| --- | :---: | ---: |"), "got {md:?}");
    }

    #[test]
    fn test_callout_blockquote_when_enabled() {
        // 1×1 fully-bold tables become `> **...**` when the option is on.
        let mut table = Table::new();
        let mut para = Paragraph::new();
        para.runs
            .push(TextRun::styled("Important note", TextStyle::bold()));
        let cell = Cell {
            content: vec![para],
            ..Cell::with_text("")
        };
        table.add_row(Row {
            cells: vec![cell],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default().with_callout_blockquote(true);
        let md = render_table(&table, &options, &empty_resource_map());
        assert!(md.starts_with("> **Important note**"), "got {md:?}");
        assert!(!md.contains("|"), "should not render as table: {md:?}");
    }

    #[test]
    fn test_callout_blockquote_off_by_default() {
        let mut table = Table::new();
        let mut para = Paragraph::new();
        para.runs.push(TextRun::styled("X", TextStyle::bold()));
        let cell = Cell {
            content: vec![para],
            ..Cell::with_text("")
        };
        table.add_row(Row {
            cells: vec![cell],
            is_header: false,
            ..Default::default()
        });

        let md = render_table(&table, &RenderOptions::default(), &empty_resource_map());
        assert!(md.contains("|"), "default should keep table form: {md:?}");
    }

    #[test]
    fn test_table_cell_carriage_returns_do_not_split_rows() {
        // Defense-in-depth: even if model text carries a bare CR (e.g. a
        // Document built programmatically), a pipe-table row must stay on
        // one physical line (issue #7).
        let mut table = Table::new();
        table.add_row(Row {
            cells: vec![
                Cell::with_text("line one\rline two"),
                Cell::with_text("a\r\nb"),
            ],
            is_header: false,
            ..Default::default()
        });

        let md = render_table(&table, &RenderOptions::default(), &empty_resource_map());
        assert!(!md.contains('\r'), "bare CR leaked into table: {md:?}");
        let row_line = md
            .lines()
            .find(|l| l.contains("line one"))
            .expect("row missing");
        assert!(
            row_line.contains("line two") && row_line.ends_with('|'),
            "row split across lines: {md:?}"
        );
    }

    #[test]
    fn test_page_break_default_off() {
        // PageBreak no longer emits a horizontal rule unless opted in.
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("Before"));
        section.content.push(Block::PageBreak);
        section.add_paragraph(Paragraph::with_text("After"));
        doc.add_section(section);

        let md = to_markdown(&doc, &RenderOptions::default()).unwrap();
        assert!(
            !md.contains("---"),
            "page break should not emit ---: {md:?}"
        );

        let md_lossless = to_markdown(&doc, &RenderOptions::lossless()).unwrap();
        assert!(
            md_lossless.contains("---"),
            "lossless preset should emit ---"
        );
    }

    #[test]
    fn test_headers_footers_default_off() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.header = Some(vec![Paragraph::with_text("Page header text")]);
        section.footer = Some(vec![Paragraph::with_text("Page footer text")]);
        section.add_paragraph(Paragraph::with_text("Body."));
        doc.add_section(section);

        let md = to_markdown(&doc, &RenderOptions::default()).unwrap();
        assert!(!md.contains("Page header text"), "got {md:?}");
        assert!(!md.contains("Page footer text"), "got {md:?}");
    }

    #[test]
    fn test_consecutive_list_items_are_tight() {
        use crate::model::{ListInfo, ListType};
        let mut doc = Document::new();
        let mut section = Section::new(0);

        let mk_item = |text: &str| -> Paragraph {
            let mut p = Paragraph::with_text(text);
            p.list_info = Some(ListInfo {
                list_type: ListType::Bullet,
                level: 0,
                number: None,
                marker_image: None,
                marker_text: None,
            });
            p
        };
        section.add_paragraph(mk_item("Alpha"));
        section.add_paragraph(mk_item("Bravo"));
        section.add_paragraph(mk_item("Charlie"));
        section.add_paragraph(Paragraph::with_text("After list."));
        doc.add_section(section);

        let options = RenderOptions::default();
        let md = to_markdown(&doc, &options).unwrap();

        // Tight list: items separated by single newline (no blank line between).
        assert!(
            md.contains("- Alpha\n- Bravo\n- Charlie"),
            "expected tight list, got {md:?}"
        );
        // Blank line still separates the list from the following paragraph.
        assert!(md.contains("- Charlie\n\nAfter list."), "got {md:?}");
    }

    /// A nested item is indented to the content column of the item it belongs to: the
    /// width of that item's marker (CommonMark 0.31, 5.2 «List items»). Under `1. ` that is
    /// three spaces, under `10. ` four, under `- ` two; fewer than that and the sub-items
    /// end the parent list and start a list of their own.
    #[test]
    fn test_nested_items_are_indented_to_the_parent_items_content() {
        use crate::model::{ListInfo, ListType};
        let item = |text: &str, list_type: ListType, level: u8, number: Option<u32>| {
            let mut p = Paragraph::with_text(text);
            p.list_info = Some(ListInfo {
                list_type,
                level,
                number,
                marker_image: None,
                marker_text: None,
            });
            p
        };
        let mut doc = Document::new();
        let mut section = Section::new(0);
        for p in [
            item("Water levels", ListType::Numbered, 0, Some(1)),
            item("North basin", ListType::Bullet, 1, None),
            item("Gauge 7", ListType::Numbered, 2, Some(1)),
            item("South basin", ListType::Bullet, 1, None),
            item("Equipment", ListType::Numbered, 0, Some(10)),
            item("Pumps", ListType::Bullet, 1, None),
        ] {
            section.add_paragraph(p);
        }
        doc.add_section(section);

        let md = to_markdown(&doc, &RenderOptions::default()).unwrap();

        assert!(
            md.contains(
                "1. Water levels\n   - North basin\n     1. Gauge 7\n   - South basin\n10. Equipment\n    - Pumps"
            ),
            "got {md:?}"
        );
    }

    /// An item whose parent items are not in the document (a list that opens at level 2)
    /// has nothing to nest under: it is written at the margin, not indented into an
    /// indented code block.
    #[test]
    fn test_an_item_without_a_parent_item_is_not_indented() {
        use crate::model::{ListInfo, ListType};
        let mut p = Paragraph::with_text("Orphan");
        p.list_info = Some(ListInfo {
            list_type: ListType::Bullet,
            level: 2,
            number: None,
            marker_image: None,
            marker_text: None,
        });
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("Before."));
        section.add_paragraph(p);
        doc.add_section(section);

        let md = to_markdown(&doc, &RenderOptions::default()).unwrap();

        assert!(md.contains("Before.\n\n- Orphan"), "got {md:?}");
    }

    /// `cleanup: None` has to mean no post-processing. Blank runs that the *document* asked
    /// for are content — a consumer that diffs the output, cites it by line number, or
    /// chunks it for retrieval is entitled to get them back unchanged.
    #[test]
    fn test_no_cleanup_leaves_document_blank_lines_alone() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        // A paragraph holding nothing but a space is an ordinary artifact of authored
        // documents, and it is the document's own vertical spacing — not the renderer's.
        section.add_paragraph(Paragraph::with_text("First."));
        section.add_paragraph(Paragraph::with_text(" "));
        section.add_paragraph(Paragraph::with_text(" "));
        section.add_paragraph(Paragraph::with_text("Second."));
        doc.add_section(section);

        let options = RenderOptions::lossless();
        assert!(options.cleanup.is_none());
        let raw = to_markdown(&doc, &options).unwrap();

        let mut collapsing = RenderOptions::lossless();
        collapsing.cleanup = Some(crate::render::options::CleanupOptions::minimal());
        let cleaned = to_markdown(&doc, &collapsing).unwrap();

        assert!(
            raw.matches('\n').count() > cleaned.matches('\n').count(),
            "cleanup must be the only thing that collapses blank lines\n  raw: {raw:?}\n  cleaned: {cleaned:?}"
        );
    }

    #[test]
    fn test_blank_lines_collapsed_without_cleanup() {
        // A thematic break follows a paragraph that already ends with a blank line, so a
        // break that prepends its own newline yields three in a row. The renderer emits the
        // separator it actually needs instead, which is what lets this hold with no cleanup
        // configured — repairing it afterwards would mean post-processing that `cleanup:
        // None` promised not to do.
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("Before break."));
        section.content.push(Block::PageBreak);
        section.add_paragraph(Paragraph::with_text("After break."));
        doc.add_section(section);

        // Page breaks are now opt-in (F8). Use the lossless preset so the
        // PageBreak block actually emits the `---` rule whose surrounding
        // newlines we want to verify get collapsed.
        let options = RenderOptions::lossless();
        assert!(options.cleanup.is_none());

        let md = to_markdown(&doc, &options).unwrap();

        assert!(
            !md.contains("\n\n\n"),
            "output must not contain 3+ consecutive newlines: {:?}",
            md
        );
        assert!(md.contains("Before break."));
        assert!(md.contains("After break."));
        assert!(md.contains("---"));
    }

    #[test]
    fn test_frontmatter() {
        let mut doc = Document::new();
        doc.metadata.title = Some("Test Title".to_string());
        doc.metadata.author = Some("Test Author".to_string());

        let options = RenderOptions::new().with_frontmatter(true);
        let md = to_markdown(&doc, &options).unwrap();
        assert!(md.starts_with("---\n"));
        assert!(md.contains("title: \"Test Title\""));
        assert!(md.contains("author: \"Test Author\""));
    }

    #[test]
    fn test_korean_bullet_marker_not_heading() {
        // Paragraphs starting with Korean bullet markers should not be headings
        let para = Paragraph::heading(HeadingLevel::H2, "ㅇ항목 내용입니다");
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());

        assert!(
            !md.contains("##"),
            "Korean bullet marker should not be heading: {}",
            md
        );
        assert!(
            md.contains("ㅇ항목"),
            "Content should still be present: {}",
            md
        );
    }

    /// A long title is a title: the explicit style decides, and a single sentence of any
    /// length does not read as body text. Measured by length, this was a plain paragraph.
    #[test]
    fn test_long_single_sentence_heading_kept() {
        let title = "3. Perspective of supply and demand balance of wood pellets and cost structure in Japan";
        assert!(title.chars().count() > 80);
        let para = Paragraph::heading(HeadingLevel::H1, title);
        let md = render_paragraph(
            &para,
            &RenderOptions::default(),
            None,
            &empty_resource_map(),
        );
        assert!(md.starts_with("# 3. Perspective"), "{}", md);
    }

    #[test]
    fn test_long_text_not_heading() {
        // Very long text (>80 chars) should not be treated as a heading
        let long_text = "이것은 매우 긴 문장입니다. 제목으로 사용하기에는 너무 길어서 본문으로 처리되어야 합니다. 일반적인 제목은 짧고 간결해야 하며, 본문과 구분되어야 합니다.";
        assert!(
            long_text.chars().count() > 80,
            "Test text should be longer than 80 chars"
        );

        let para = Paragraph::heading(HeadingLevel::H3, long_text);
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());

        assert!(
            !md.contains("###"),
            "Long text should not have heading markers: {}",
            md
        );
        assert!(
            md.contains("이것은 매우"),
            "Content should still be present: {}",
            md
        );
    }

    #[test]
    fn test_max_heading_level_capped() {
        // Heading levels beyond max (4) should be capped
        let para = Paragraph::heading(HeadingLevel::H6, "Deep Heading");
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());

        // Default max_heading_level is now 4
        assert!(
            md.contains("#### Deep Heading"),
            "Heading level 6 should be capped to 4: {}",
            md
        );
        assert!(
            !md.contains("######"),
            "Should not have 6 hash marks: {}",
            md
        );
    }

    #[test]
    fn test_arrow_marker_not_heading() {
        // Paragraphs starting with arrow markers should not be headings
        let para = Paragraph::heading(HeadingLevel::H2, "→ 다음 단계로 이동");
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());

        assert!(
            !md.contains("##"),
            "Arrow marker should not be heading: {}",
            md
        );
    }

    #[test]
    fn test_table_cell_with_bold_text() {
        let mut table = Table::new();

        // Create header row
        let header = Row::header(vec![Cell::header("Header")]);
        table.add_row(header);

        // Create data row with bold text in cell
        let mut bold_para = Paragraph::new();
        bold_para
            .runs
            .push(TextRun::styled("ClusterPlex v5.0", TextStyle::bold()));

        let cell = Cell {
            content: vec![bold_para],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: crate::model::CellAlignment::Left,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        table.add_row(Row {
            cells: vec![cell],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default();
        let md = render_table(&table, &options, &empty_resource_map());

        // Should contain bold formatting
        assert!(
            md.contains("**ClusterPlex v5.0**"),
            "Expected bold formatting, got: {}",
            md
        );
    }

    #[test]
    fn test_table_cell_with_italic_text() {
        let mut table = Table::new();

        // Create header row
        let header = Row::header(vec![Cell::header("Header")]);
        table.add_row(header);

        // Create data row with italic text in cell
        let mut italic_para = Paragraph::new();
        italic_para
            .runs
            .push(TextRun::styled("emphasis", TextStyle::italic()));

        let cell = Cell {
            content: vec![italic_para],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: crate::model::CellAlignment::Left,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        table.add_row(Row {
            cells: vec![cell],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default();
        let md = render_table(&table, &options, &empty_resource_map());

        // Should contain italic formatting
        assert!(
            md.contains("*emphasis*"),
            "Expected italic formatting, got: {}",
            md
        );
    }

    #[test]
    fn test_table_cell_with_multiple_paragraphs() {
        let mut table = Table::new();

        // Create header row
        let header = Row::header(vec![Cell::header("Steps")]);
        table.add_row(header);

        // Create data row with multiple paragraphs in cell
        let para1 = Paragraph::with_text("1. Active 서버 어댑터 Disable");
        let para2 = Paragraph::with_text("2. Standby 서버 어댑터 Enable");

        let cell = Cell {
            content: vec![para1, para2],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: crate::model::CellAlignment::Left,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        table.add_row(Row {
            cells: vec![cell],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default();
        let md = render_table(&table, &options, &empty_resource_map());

        // Should contain <br> between paragraphs
        assert!(
            md.contains("<br>"),
            "Expected <br> separator between paragraphs, got: {}",
            md
        );
        assert!(
            md.contains("1. Active"),
            "Expected first paragraph content, got: {}",
            md
        );
        assert!(
            md.contains("2. Standby"),
            "Expected second paragraph content, got: {}",
            md
        );
    }

    #[test]
    fn test_table_cell_with_mixed_formatting() {
        let mut table = Table::new();

        // Create header row
        let header = Row::header(vec![Cell::header("OS"), Cell::header("리소스 타입")]);
        table.add_row(header);

        // Create data row with bold header label and normal value
        let mut para1 = Paragraph::new();
        para1.runs.push(TextRun::styled("OS", TextStyle::bold()));

        let mut para2 = Paragraph::new();
        para2.runs.push(TextRun::plain("Linux"));

        let cell1 = Cell {
            content: vec![para1],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: crate::model::CellAlignment::Left,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        let cell2 = Cell {
            content: vec![para2],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: crate::model::CellAlignment::Left,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        table.add_row(Row {
            cells: vec![cell1, cell2],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default();
        let md = render_table(&table, &options, &empty_resource_map());

        // Should contain both bold and plain text
        assert!(md.contains("**OS**"), "Expected bold OS, got: {}", md);
        assert!(md.contains("Linux"), "Expected Linux text, got: {}", md);
    }

    /// A run's trailing space separates it from the next run — it is not part of the link
    /// label. Inside the brackets it renders in the wrong place and the raw Markdown reads
    /// `](url)`, which downstream tokenizers see as one glued token.
    #[test]
    fn test_hyperlink_trailing_space_stays_outside_the_link() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun {
            text: "See the docs ".to_string(),
            hyperlink: Some("https://example.com".to_string()),
            ..Default::default()
        });
        para.runs.push(TextRun::plain("and continue"));

        let md = render_paragraph(
            &para,
            &RenderOptions::default(),
            None,
            &empty_resource_map(),
        );
        assert_eq!(md, "[See the docs](https://example.com) and continue");
    }

    /// CommonMark refuses a closing emphasis delimiter that is preceded by whitespace, so
    /// `**bold **` is not bold at all — the asterisks render literally.
    #[test]
    fn test_emphasis_trailing_space_stays_outside_the_delimiters() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun {
            text: "bold ".to_string(),
            style: TextStyle {
                bold: true,
                ..Default::default()
            },
            ..Default::default()
        });
        para.runs.push(TextRun::plain("after"));

        let md = render_paragraph(
            &para,
            &RenderOptions::default(),
            None,
            &empty_resource_map(),
        );
        assert_eq!(md, "**bold** after");
    }

    /// A run that is only whitespace is the separator between its neighbours. Wrapping it in
    /// markup would emit delimiters around nothing.
    #[test]
    fn test_whitespace_only_run_is_a_separator_not_content() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun::plain("word"));
        para.runs.push(TextRun {
            text: " ".to_string(),
            style: TextStyle {
                bold: true,
                ..Default::default()
            },
            ..Default::default()
        });
        para.runs.push(TextRun::plain("next"));

        let md = render_paragraph(
            &para,
            &RenderOptions::default(),
            None,
            &empty_resource_map(),
        );
        assert_eq!(md, "word next");
    }

    #[test]
    fn test_line_break_rendering() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun {
            text: "First line".to_string(),
            style: TextStyle::default(),
            hyperlink: None,
            line_break: true,
            page_break: false,
            revision: RevisionType::None,
            note: None,
        });
        para.runs.push(TextRun::plain("Second line"));

        // Without preserve_line_breaks option
        let options = RenderOptions::default();
        let md = render_paragraph(&para, &options, None, &empty_resource_map());
        assert!(
            !md.contains("  \n"),
            "Should not contain line break when preserve_line_breaks is false: {}",
            md
        );

        // With preserve_line_breaks option
        let options_with_breaks = RenderOptions::new().with_preserve_breaks(true);
        let md_with_breaks =
            render_paragraph(&para, &options_with_breaks, None, &empty_resource_map());
        assert!(
            md_with_breaks.contains("First line  \n"),
            "Should contain Markdown line break: {}",
            md_with_breaks
        );
        assert!(
            md_with_breaks.contains("Second line"),
            "Should contain second line: {}",
            md_with_breaks
        );
    }

    #[test]
    fn test_table_cell_line_break_rendering_with_preserve_breaks() {
        let mut table = Table::new();
        table.add_row(Row::header(vec![Cell::header("Notes")]));
        table.add_row(Row {
            cells: vec![Cell {
                content: vec![Paragraph {
                    runs: vec![
                        TextRun {
                            text: "First line".to_string(),
                            line_break: true,
                            ..Default::default()
                        },
                        TextRun::plain("Second line"),
                    ],
                    ..Default::default()
                }],
                nested_tables: Vec::new(),
                col_span: 1,
                row_span: 1,
                alignment: CellAlignment::Left,
                vertical_alignment: crate::model::VerticalAlignment::Top,
                is_header: false,
                background: None,
                background_image: None,
                ..Default::default()
            }],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::new().with_preserve_breaks(true);
        let md = render_table(&table, &options, &empty_resource_map());

        assert!(
            md.contains("First line<br>Second line"),
            "Expected preserved line break in table cell, got: {md}"
        );
    }

    /// A table of one row, `merged` spanning two columns, holding `nested` in its first cell.
    fn holder_with_nested(nested: Table) -> Table {
        let mut first = Cell::with_text("holder");
        first.nested_tables.push(nested);
        let mut spanning = Cell::with_text("wide");
        spanning.col_span = 2;
        let mut table = Table::new();
        table.add_row(row_of(vec![first, spanning]));
        table
    }

    fn row_of(cells: Vec<Cell>) -> Row {
        Row {
            cells,
            ..Row::default()
        }
    }

    fn spanned(text: &str, row_span: u32, col_span: u32) -> Cell {
        Cell {
            row_span,
            col_span,
            ..Cell::with_text(text)
        }
    }

    fn table_of(rows: Vec<Vec<Cell>>) -> Table {
        let mut table = Table::new();
        for cells in rows {
            table.add_row(row_of(cells));
        }
        table
    }

    fn repeated(table: &Table) -> Vec<String> {
        let options =
            RenderOptions::new().with_table_fallback(crate::render::TableFallback::Repeat);
        render_table(table, &options, &empty_resource_map())
            .lines()
            .map(str::to_string)
            .collect()
    }

    /// `Repeat` writes a merged cell's text into every position it covers, so a row read on
    /// its own still carries its group -- as `pandas.read_html` copies a spanning cell into
    /// each cell it spans.
    #[test]
    fn repeat_writes_a_vertical_merge_into_every_row_it_spans() {
        let table = table_of(vec![
            vec![Cell::with_text("Field"), Cell::with_text("Project")],
            vec![spanned("Education", 3, 1), Cell::with_text("Textbooks")],
            vec![Cell::with_text("Tutoring")],
            vec![Cell::with_text("Training")],
            vec![Cell::with_text("Welfare"), Cell::with_text("Care")],
        ]);
        assert_eq!(
            repeated(&table),
            [
                "| Field | Project |",
                "| --- | --- |",
                "| Education | Textbooks |",
                "| Education | Tutoring |",
                "| Education | Training |",
                "| Welfare | Care |",
            ]
        );
        let flattened = render_table(&table, &RenderOptions::new(), &empty_resource_map());
        assert!(flattened.contains("|  | Tutoring |"), "{flattened}");
    }

    #[test]
    fn repeat_fills_a_block_merge_and_keeps_later_cells_in_their_columns() {
        let table = table_of(vec![
            vec![spanned("A", 2, 2), Cell::with_text("b")],
            vec![Cell::with_text("c")],
            vec![
                Cell::with_text("d"),
                Cell::with_text("e"),
                Cell::with_text("f"),
            ],
        ]);
        let rows = repeated(&table);
        assert_eq!(rows[0], "| A | A | b |");
        assert_eq!(rows[2], "| A | A | c |");
        assert_eq!(rows[3], "| d | e | f |");
    }

    #[test]
    fn repeat_clips_a_span_that_runs_past_the_table() {
        let table = table_of(vec![
            vec![spanned("A", 5, 1), Cell::with_text("b")],
            vec![Cell::with_text("c")],
        ]);
        assert_eq!(
            repeated(&table),
            ["| A | b |", "| --- | --- |", "| A | c |"]
        );
    }

    #[test]
    fn repeat_leaves_a_table_without_merges_unchanged() {
        let table = table_of(vec![
            vec![Cell::with_text("a"), Cell::with_text("b")],
            vec![Cell::with_text("c"), Cell::with_text("d")],
        ]);
        let flattened = render_table(&table, &RenderOptions::new(), &empty_resource_map());
        assert_eq!(repeated(&table).join("\n") + "\n", flattened);
    }

    fn inner_table() -> Table {
        let mut inner = Table::new();
        inner.add_row(row_of(vec![
            Cell::with_text("inner a"),
            Cell::with_text("inner b"),
        ]));
        inner
    }

    #[test]
    fn a_nested_table_follows_a_holder_written_as_html() {
        // A merged cell sends the holder to the HTML fallback, which used to return before
        // the nested tables were written: they vanished from the output.
        let options = RenderOptions::new().with_table_fallback(crate::render::TableFallback::Html);
        let md = render_table(
            &holder_with_nested(inner_table()),
            &options,
            &empty_resource_map(),
        );
        assert!(md.contains("<table>"), "holder is HTML, got: {md}");
        let holder_at = md.find("holder").expect("holder text");
        let nested_at = md
            .find("inner a")
            .expect("the nested table must be written");
        assert!(
            holder_at < nested_at,
            "nested follows its holder, got: {md}"
        );
    }

    #[test]
    fn an_empty_paragraph_does_not_end_an_html_table() {
        let mut cell = Cell::with_text("first");
        cell.content.push(Paragraph::new());
        cell.content.push(Paragraph::with_text("second"));
        cell.col_span = 2;
        let mut table = Table::new();
        table.add_row(row_of(vec![Cell::with_text("a"), Cell::with_text("b")]));
        table.add_row(row_of(vec![cell]));
        let options = RenderOptions::new().with_table_fallback(crate::render::TableFallback::Html);
        let md = render_table(&table, &options, &empty_resource_map());
        assert!(md.contains(">first\nsecond</td>"), "got: {md}");
    }

    #[test]
    fn a_nested_table_follows_a_holder_written_as_a_callout() {
        // A 1x1 emphasized table is written as a blockquote; the nested table is not
        // part of the quote and must still be written.
        let mut cell = Cell::with_text("note");
        for run in cell.content[0].runs.iter_mut() {
            run.style.bold = true;
        }
        cell.nested_tables.push(inner_table());
        let mut table = Table::new();
        table.add_row(row_of(vec![cell]));
        let mut options = RenderOptions::new();
        options.callout_blockquote = true;
        let md = render_table(&table, &options, &empty_resource_map());
        assert!(md.contains("> **note**"), "holder is a callout, got: {md}");
        assert!(
            md.contains("inner a"),
            "nested table must be written, got: {md}"
        );
    }

    #[test]
    fn test_html_table_fallback_escapes_special_chars() {
        let mut table = Table::new();
        table.add_row(Row::header(vec![Cell::header("Header")]));
        table.add_row(Row {
            cells: vec![Cell {
                content: vec![Paragraph::with_text("<unsafe> & value")],
                nested_tables: Vec::new(),
                col_span: 2,
                row_span: 1,
                alignment: CellAlignment::Left,
                vertical_alignment: crate::model::VerticalAlignment::Top,
                is_header: false,
                background: None,
                background_image: None,
                ..Default::default()
            }],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::new().with_table_fallback(crate::render::TableFallback::Html);
        let md = render_table(&table, &options, &empty_resource_map());

        assert!(
            md.contains("&lt;unsafe&gt; &amp; value"),
            "Expected HTML-escaped table cell content, got: {md}"
        );
    }

    #[test]
    fn test_table_cell_alignment_rendering() {
        let mut table = Table::new();

        // Create header row
        let header = Row::header(vec![
            Cell::header("Left"),
            Cell::header("Center"),
            Cell::header("Right"),
        ]);
        table.add_row(header);

        // Create data row with different alignments
        let left_cell = Cell {
            content: vec![Paragraph::with_text("L")],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: CellAlignment::Left,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        let center_cell = Cell {
            content: vec![Paragraph::with_text("C")],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: CellAlignment::Center,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        let right_cell = Cell {
            content: vec![Paragraph::with_text("R")],
            nested_tables: Vec::new(),
            col_span: 1,
            row_span: 1,
            alignment: CellAlignment::Right,
            vertical_alignment: crate::model::VerticalAlignment::Top,
            is_header: false,
            background: None,
            background_image: None,
            ..Default::default()
        };

        table.add_row(Row {
            cells: vec![left_cell, center_cell, right_cell],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::default();
        let md = render_table(&table, &options, &empty_resource_map());

        // Should contain alignment markers in separator row
        assert!(
            md.contains("| --- |"),
            "Expected left alignment marker, got: {}",
            md
        );
        assert!(
            md.contains("| :---: |"),
            "Expected center alignment marker, got: {}",
            md
        );
        assert!(
            md.contains("| ---: |"),
            "Expected right alignment marker, got: {}",
            md
        );
    }

    #[test]
    fn test_render_header_footer() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.header = Some(vec![Paragraph::with_text("My Header")]);
        section.footer = Some(vec![Paragraph::with_text("Page 1 of 10")]);
        section.add_paragraph(Paragraph::with_text("Body content"));
        doc.add_section(section);

        // Header/Footer rendering is now opt-in (F10).
        let options = RenderOptions::lossless();
        let md = to_markdown(&doc, &options).unwrap();

        assert!(
            md.contains("> *Header: My Header*"),
            "Expected header in output, got: {}",
            md
        );
        assert!(
            md.contains("> *Footer: Page 1 of 10*"),
            "Expected footer in output, got: {}",
            md
        );
        // Verify ordering: header before body, footer after body
        let header_pos = md.find("> *Header:").unwrap();
        let body_pos = md.find("Body content").unwrap();
        let footer_pos = md.find("> *Footer:").unwrap();
        assert!(header_pos < body_pos, "Header should appear before body");
        assert!(body_pos < footer_pos, "Footer should appear after body");
    }

    #[test]
    fn test_render_header_footer_multiple_paragraphs() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.header = Some(vec![
            Paragraph::with_text("Company"),
            Paragraph::with_text("Department"),
        ]);
        section.add_paragraph(Paragraph::with_text("Content"));
        doc.add_section(section);

        let options = RenderOptions::lossless();
        let md = to_markdown(&doc, &options).unwrap();

        assert!(
            md.contains("> *Header: Company | Department*"),
            "Multiple header paragraphs should be joined with ' | ', got: {}",
            md
        );
    }

    #[test]
    fn test_render_no_header_footer() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("Body only"));
        doc.add_section(section);

        let options = RenderOptions::default();
        let md = to_markdown(&doc, &options).unwrap();

        assert!(!md.contains("Header:"), "No header should be rendered");
        assert!(!md.contains("Footer:"), "No footer should be rendered");
    }

    #[test]
    fn test_html_table_vmerge_rowspan() {
        // BUG-2: vMerge origin cells must carry correct rowspan in HTML fallback
        let mut table = Table::new();

        // Row 0: [A(rowspan=2), B]
        table.add_row(Row {
            cells: vec![
                Cell {
                    content: vec![Paragraph::with_text("A")],
                    nested_tables: vec![],
                    col_span: 1,
                    row_span: 2,
                    alignment: CellAlignment::Left,
                    vertical_alignment: crate::model::VerticalAlignment::Top,
                    is_header: false,
                    background: None,
                    background_image: None,
                    ..Default::default()
                },
                Cell {
                    content: vec![Paragraph::with_text("B")],
                    nested_tables: vec![],
                    col_span: 1,
                    row_span: 1,
                    alignment: CellAlignment::Left,
                    vertical_alignment: crate::model::VerticalAlignment::Top,
                    is_header: false,
                    background: None,
                    background_image: None,
                    ..Default::default()
                },
            ],
            is_header: false,
            ..Default::default()
        });
        // Row 1: [C] (A's continuation is absent from cells, C is at col 1)
        table.add_row(Row {
            cells: vec![Cell {
                content: vec![Paragraph::with_text("C")],
                nested_tables: vec![],
                col_span: 1,
                row_span: 1,
                alignment: CellAlignment::Left,
                vertical_alignment: crate::model::VerticalAlignment::Top,
                is_header: false,
                background: None,
                background_image: None,
                ..Default::default()
            }],
            is_header: false,
            ..Default::default()
        });

        let options = RenderOptions::new().with_table_fallback(crate::render::TableFallback::Html);
        let html = render_table(&table, &options, &empty_resource_map());

        assert!(
            html.contains("rowspan=\"2\""),
            "Expected rowspan=2 on origin cell, got: {html}"
        );
    }

    #[test]
    fn a_bulleted_heading_is_a_heading_without_its_bullet() {
        use crate::model::{ListInfo, ListType};

        let mut para = Paragraph::new();
        para.runs.push(TextRun::plain("Item text"));
        para.heading = HeadingLevel::from_number(1);
        para.list_info = Some(ListInfo {
            level: 0,
            number: None,
            marker_image: None,
            marker_text: None,
            list_type: ListType::Bullet,
        });

        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(para);
        doc.add_section(section);

        let options = RenderOptions::default();
        let md = to_markdown(&doc, &options).unwrap();

        assert_eq!(md.trim(), "# Item text");
    }

    #[test]
    fn test_frontmatter_format_field() {
        // FEAT-3: frontmatter must include format field
        use crate::detect::FormatType;

        let mut doc = Document::new();
        doc.format = FormatType::Docx;
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("Content"));
        doc.add_section(section);

        let options = RenderOptions::new().with_frontmatter(true);
        let md = to_markdown(&doc, &options).unwrap();

        assert!(
            md.contains("format: docx"),
            "Expected 'format: docx' in frontmatter, got: {md}"
        );
    }
}
