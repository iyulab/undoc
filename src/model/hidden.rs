//! What a document holds but does not show: hidden text, shapes, sheets and slides.
//!
//! The model keeps it, marked ([`TextStyle::hidden`], [`InlineImage::hidden`],
//! [`Section::visibility`]); the renderers leave it out unless
//! [`RenderOptions::include_hidden`](crate::render::RenderOptions::include_hidden) asks for it,
//! and [`Document::hidden_content`] says how much of it there is.

use std::borrow::Cow;
use std::collections::HashSet;
use std::ops::AddAssign;

use serde::{Deserialize, Serialize};

use super::{Block, Document, Paragraph, Resource, Section, Table, TextRun};

/// Whether a sheet or a slide is shown by the application that opens the document.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum Visibility {
    /// Shown.
    #[default]
    Visible,
    /// A hidden sheet, which its user can unhide, or a slide the show passes over.
    Hidden,
    /// A sheet hidden so that the application does not even offer to unhide it.
    VeryHidden,
}

impl Visibility {
    /// Whether the sheet or slide is shown.
    pub fn is_visible(&self) -> bool {
        *self == Visibility::Visible
    }
}

/// Whether a worksheet's row is shown.
///
/// A row that is not is written like the rest, and said here and in the JSON: filters and
/// outlines put rows away for the moment, so what to do with one is the reader's to decide.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum RowVisibility {
    /// Shown.
    #[default]
    Visible,
    /// Hidden by hand, or folded away with its outline group.
    Hidden,
    /// Left out by the filter in force over it. A file marks such a row like one hidden by
    /// hand, so one hidden by hand among filtered rows is said to be filtered too.
    Filtered,
}

impl RowVisibility {
    /// Whether the row is shown.
    pub fn is_visible(&self) -> bool {
        *self == RowVisibility::Visible
    }
}

/// How much of a document, or of one section, is hidden.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct HiddenContent {
    /// Hidden sheets or slides. What they hold is not counted again below.
    pub sections: usize,
    /// Characters of hidden text, that of hidden shapes included, in the sections that are shown.
    pub characters: usize,
    /// Hidden pictures, and those standing in hidden text, in the sections that are shown.
    pub images: usize,
}

impl HiddenContent {
    /// Whether nothing is hidden.
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

impl AddAssign for HiddenContent {
    fn add_assign(&mut self, other: Self) {
        self.sections += other.sections;
        self.characters += other.characters;
        self.images += other.images;
    }
}

impl Document {
    /// How much of the document is hidden: what the renderers leave out by default.
    pub fn hidden_content(&self) -> HiddenContent {
        let mut total = HiddenContent::default();
        for section in &self.sections {
            total += section.hidden_content();
        }
        total
    }

    /// The document as the renderers write it: without what is hidden, or, with
    /// `include_hidden`, with it as ordinary content. Hidden sections stay in place, empty, so
    /// that the others keep their numbers.
    ///
    /// Borrowed where nothing is hidden. Otherwise a copy whose resources are described but
    /// carry no data.
    pub fn as_rendered(&self, include_hidden: bool) -> Cow<'_, Document> {
        if self.hidden_content().is_empty() {
            return Cow::Borrowed(self);
        }
        // The renderers name resources; they do not read them.
        let named = |resource: &Resource| Resource {
            resource_type: resource.resource_type,
            filename: resource.filename.clone(),
            mime_type: resource.mime_type.clone(),
            data: Vec::new(),
            size: resource.size,
            width: resource.width,
            height: resource.height,
            alt_text: resource.alt_text.clone(),
            role: resource.role,
            companion_of: resource.companion_of.clone(),
        };
        Cow::Owned(Document {
            format: self.format,
            metadata: self.metadata.clone(),
            sections: self
                .sections
                .iter()
                .map(|section| section.as_rendered(include_hidden).into_owned())
                .collect(),
            resources: self
                .resources
                .iter()
                .map(|(id, resource)| (id.clone(), named(resource)))
                .collect(),
        })
    }
}

impl Section {
    /// How much of the section is hidden.
    pub fn hidden_content(&self) -> HiddenContent {
        let mut found = HiddenContent::default();
        if !self.visibility.is_visible() {
            found.sections = 1;
            return found;
        }
        self.visit_paragraphs(&mut |para| {
            for run in para.runs.iter().filter(|run| run.style.hidden) {
                // A hidden note reference or break is something hidden too.
                found.characters += run.text.chars().count().max(1);
            }
            found.images += para.images.iter().filter(|image| image.hidden).count();
        });
        found
    }

    /// The section as the renderers write it: see [`Document::as_rendered`].
    pub fn as_rendered(&self, include_hidden: bool) -> Cow<'_, Section> {
        if self.hidden_content().is_empty() {
            return Cow::Borrowed(self);
        }
        if include_hidden {
            let mut section = self.clone();
            section.visibility = Visibility::Visible;
            section.visit_paragraphs_mut(&mut |para| {
                para.runs
                    .iter_mut()
                    .for_each(|run| run.style.hidden = false);
                para.images
                    .iter_mut()
                    .for_each(|image| image.hidden = false);
            });
            return Cow::Owned(section);
        }
        if !self.visibility.is_visible() {
            return Cow::Owned(Section {
                index: self.index,
                name: self.name.clone(),
                visibility: self.visibility,
                ..Section::default()
            });
        }
        let mut section = self.clone();
        section.remove_hidden();
        Cow::Owned(section)
    }

    fn remove_hidden(&mut self) {
        // A note is shown where a reference to it is: one referred to from hidden text only is
        // hidden with it.
        let mut hidden = HashSet::new();
        let mut shown = HashSet::new();
        self.visit_paragraphs(&mut |para| {
            for run in &para.runs {
                if let Some(label) = &run.note {
                    let labels = if run.style.hidden {
                        &mut hidden
                    } else {
                        &mut shown
                    };
                    labels.insert(label.clone());
                }
            }
        });
        self.content.retain_mut(|block| match block {
            Block::Paragraph(para) => keep_shown(para),
            Block::Table(table) => keep_shown_in(table),
            Block::Note { label, content, .. } => {
                content.retain_mut(keep_shown);
                !content.is_empty() && (shown.contains(label) || !hidden.contains(label))
            }
            Block::PageBreak | Block::SectionBreak | Block::Image { .. } => true,
        });
        for part in [&mut self.header, &mut self.footer, &mut self.notes]
            .into_iter()
            .flatten()
        {
            part.retain_mut(keep_shown);
        }
    }

    /// Every paragraph of the section, those of its tables, notes, header and footer included.
    fn visit_paragraphs(&self, visit: &mut dyn FnMut(&Paragraph)) {
        for block in &self.content {
            match block {
                Block::Paragraph(para) => visit(para),
                Block::Table(table) => visit_table(table, visit),
                Block::Note { content, .. } => content.iter().for_each(&mut *visit),
                Block::PageBreak | Block::SectionBreak | Block::Image { .. } => {}
            }
        }
        for part in [&self.header, &self.footer, &self.notes]
            .into_iter()
            .flatten()
        {
            part.iter().for_each(&mut *visit);
        }
    }

    fn visit_paragraphs_mut(&mut self, visit: &mut dyn FnMut(&mut Paragraph)) {
        for block in &mut self.content {
            match block {
                Block::Paragraph(para) => visit(para),
                Block::Table(table) => visit_table_mut(table, visit),
                Block::Note { content, .. } => content.iter_mut().for_each(&mut *visit),
                Block::PageBreak | Block::SectionBreak | Block::Image { .. } => {}
            }
        }
        for part in [&mut self.header, &mut self.footer, &mut self.notes]
            .into_iter()
            .flatten()
        {
            part.iter_mut().for_each(&mut *visit);
        }
    }
}

impl Block {
    /// The block as part of an object that is not displayed: its text and pictures marked hidden.
    #[cfg(any(feature = "xlsx", feature = "pptx"))]
    pub(crate) fn into_hidden(mut self) -> Block {
        let hide = &mut |para: &mut Paragraph| {
            para.runs.iter_mut().for_each(|run| run.style.hidden = true);
            para.images.iter_mut().for_each(|image| image.hidden = true);
        };
        match &mut self {
            Block::Paragraph(para) => hide(para),
            Block::Table(table) => visit_table_mut(table, hide),
            Block::Note { content, .. } => content.iter_mut().for_each(hide),
            Block::PageBreak | Block::SectionBreak => {}
            // A picture is marked where it stands in a paragraph.
            Block::Image {
                resource_id,
                alt_text,
                width,
                height,
            } => {
                let mut para = Paragraph::new();
                para.images.push(super::InlineImage {
                    resource_id: std::mem::take(resource_id),
                    alt_text: alt_text.take(),
                    width: *width,
                    height: *height,
                    hidden: true,
                });
                return Block::Paragraph(para);
            }
        }
        self
    }
}

fn visit_table(table: &Table, visit: &mut dyn FnMut(&Paragraph)) {
    for cell in table.rows.iter().flat_map(|row| &row.cells) {
        cell.content.iter().for_each(&mut *visit);
        for nested in &cell.nested_tables {
            visit_table(nested, visit);
        }
    }
}

fn visit_table_mut(table: &mut Table, visit: &mut dyn FnMut(&mut Paragraph)) {
    for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
        cell.content.iter_mut().for_each(&mut *visit);
        for nested in &mut cell.nested_tables {
            visit_table_mut(nested, visit);
        }
    }
}

/// Take the hidden runs and pictures out of a paragraph; `false` when that leaves nothing of it.
fn keep_shown(para: &mut Paragraph) -> bool {
    let before = (para.runs.len(), para.images.len());
    para.runs.retain(|run| !run.style.hidden);
    para.images.retain(|image| !image.hidden);
    let holds = |run: &TextRun| {
        !run.text.is_empty() || run.note.is_some() || run.line_break || run.page_break
    };
    before == (para.runs.len(), para.images.len())
        || !para.images.is_empty()
        || para.runs.iter().any(holds)
}

/// Take what is hidden out of a table; `false` when that leaves no cell with anything in it.
fn keep_shown_in(table: &mut Table) -> bool {
    let mut removed = false;
    let mut holds = false;
    for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
        let mut hidden = false;
        visit_cell_hidden(cell, &mut hidden);
        removed |= hidden;
        cell.content.retain_mut(keep_shown);
        cell.nested_tables.retain_mut(keep_shown_in);
        holds |= !cell.is_empty() || !cell.nested_tables.is_empty();
    }
    holds || !removed
}

fn visit_cell_hidden(cell: &super::Cell, hidden: &mut bool) {
    let mut check = |para: &Paragraph| {
        *hidden |= para.runs.iter().any(|run| run.style.hidden)
            || para.images.iter().any(|image| image.hidden);
    };
    cell.content.iter().for_each(&mut check);
    for nested in &cell.nested_tables {
        visit_table(nested, &mut check);
    }
}
