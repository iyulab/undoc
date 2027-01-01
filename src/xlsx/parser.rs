//! XLSX parser implementation.

use std::borrow::Cow;

use crate::container::OoxmlContainer;
use crate::decode::{normalize_line_endings, resolve_general_ref};
use crate::error::{Error, Result};
use crate::model::{
    Block, Cell, Document, InlineImage, Metadata, Paragraph, Resource, ResourceRole, Section,
    Table, TextRun, Visibility,
};
use crate::sheet::{MergeRange, SheetTableBuilder, Unshown};
use std::collections::HashMap;
#[cfg(not(target_arch = "wasm32"))]
use std::path::Path;

use super::shared_strings::SharedStrings;
use super::styles::Styles;
use super::threaded;
use super::xstring::decode_xstring;
use crate::cell_number::{CellValue, NumberFormat};

/// Sheet info from workbook.xml.
#[derive(Debug, Clone)]
struct SheetInfo {
    name: String,
    #[allow(dead_code)]
    sheet_id: String,
    rel_id: String,
    visibility: Visibility,
}

struct BuildSheetCellContext<'a> {
    hyperlink_map: &'a HashMap<String, String>,
    is_header: bool,
    /// Whether the sheet shows no zeros.
    hides_zeros: bool,
}

/// Parser for XLSX (Excel) workbooks.
pub struct XlsxParser {
    container: OoxmlContainer,
    shared_strings: SharedStrings,
    styles: Styles,
    /// The 1904 date system.
    date1904: bool,
    sheets: Vec<SheetInfo>,
    relationships: HashMap<String, String>,
}

impl XlsxParser {
    /// Open an XLSX file for parsing.
    #[cfg(not(target_arch = "wasm32"))]
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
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
        // Parse shared strings — absent is OK, malformed bytes must surface.
        let shared_strings = match container.read_xml_optional("xl/sharedStrings.xml")? {
            Some(xml) => SharedStrings::parse(&xml)?,
            None => SharedStrings::default(),
        };

        // Parse styles for number formats — absent is OK, malformed bytes must surface.
        let styles = match container.read_xml_optional("xl/styles.xml")? {
            Some(xml) => Styles::parse(&xml),
            None => Styles::default(),
        };

        // Parse workbook relationships
        let relationships = Self::parse_workbook_rels(&container)?;

        // Parse workbook for sheet info
        let (sheets, date1904) = Self::parse_workbook(&container)?;

        Ok(Self {
            container,
            shared_strings,
            styles,
            date1904,
            sheets,
            relationships,
        })
    }

    /// Parse workbook relationships.
    fn parse_workbook_rels(container: &OoxmlContainer) -> Result<HashMap<String, String>> {
        Ok(container
            .read_required_relationships_for_part("xl/workbook.xml")?
            .into_targets_by_id())
    }

    /// Parse workbook.xml for sheet info, and whether its days are counted from 1904.
    fn parse_workbook(container: &OoxmlContainer) -> Result<(Vec<SheetInfo>, bool)> {
        let mut sheets = Vec::new();
        let mut date1904 = false;
        let xml = container.read_xml("xl/workbook.xml")?;

        let mut reader = crate::decode::reader_for(&xml);
        reader.config_mut().trim_text(true);

        let mut buf = Vec::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Empty(e)) | Ok(quick_xml::events::Event::Start(e))
                    if e.name().local_name().as_ref() == "sheet" =>
                {
                    let mut name = String::new();
                    let mut sheet_id = String::new();
                    let mut rel_id = String::new();
                    let mut visibility = Visibility::Visible;

                    for attr in e.attributes().flatten() {
                        // The relationship id is `<prefix>:id` for whatever prefix the
                        // writer bound to the relationships namespace.
                        match attr.key.local_name().as_ref() {
                            "name" => {
                                // The tab shows a name on one line.
                                name = decode_xstring(&crate::decode::attr_value(&attr))
                                    .replace('\n', " ");
                            }
                            "sheetId" => {
                                sheet_id = attr.value.to_string();
                            }
                            "id" => {
                                rel_id = attr.value.to_string();
                            }
                            // ECMA-376 Part 1, 18.18.68 `ST_SheetState`.
                            "state" => {
                                visibility = match attr.value.as_ref() {
                                    "hidden" => Visibility::Hidden,
                                    "veryHidden" => Visibility::VeryHidden,
                                    _ => Visibility::Visible,
                                };
                            }
                            _ => {}
                        }
                    }

                    if !name.is_empty() {
                        sheets.push(SheetInfo {
                            name,
                            sheet_id,
                            rel_id,
                            visibility,
                        });
                    }
                }
                Ok(quick_xml::events::Event::Empty(e)) | Ok(quick_xml::events::Event::Start(e))
                    if e.name().local_name().as_ref() == "workbookPr" =>
                {
                    date1904 = e.attributes().flatten().any(|attr| {
                        attr.key.as_ref() == "date1904"
                            && matches!(attr.value.as_ref(), "1" | "true")
                    });
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok((sheets, date1904))
    }

    /// Parse the workbook and return a Document model.
    pub fn parse(&mut self) -> Result<Document> {
        let mut doc = Document::new();
        doc.format = crate::detect::FormatType::Xlsx;

        // Parse metadata
        doc.metadata = self.parse_metadata()?;

        // Resolve "Place in Cell" rich-value images once per workbook
        let rich_value_images = self.parse_rich_value_images()?;

        // Parse each sheet as a section with a table
        for (idx, sheet) in self.sheets.clone().iter().enumerate() {
            let section = self.parse_sheet_as_section(idx, sheet, &rich_value_images)?;
            doc.add_section(section);
        }

        // Extract resources (images, media)
        self.extract_resources(&mut doc)?;

        Ok(doc)
    }

    /// Stream sections (sheets) one at a time, calling `f` for each event.
    ///
    /// See [`crate::parse_file_streaming`] for the full API contract.
    pub fn for_each_section<F>(
        &mut self,
        opts: crate::streaming::SectionStreamOptions,
        mut f: F,
    ) -> Result<()>
    where
        F: FnMut(crate::streaming::ParseEvent<'_>) -> std::ops::ControlFlow<()>,
    {
        let metadata = self.parse_metadata()?;
        let section_count = self.sheets.len();

        // Build image_map from resources before streaming sections.
        let mut dummy_doc = Document::new();
        self.extract_resources(&mut dummy_doc)?;
        let image_map: std::collections::HashMap<String, String> = dummy_doc
            .resources
            .iter()
            .filter_map(|(id, r)| r.filename.as_ref().map(|name| (id.clone(), name.clone())))
            .collect();

        if f(crate::streaming::ParseEvent::DocumentStart {
            metadata: &metadata,
            section_count,
            image_map,
        })
        .is_break()
        {
            return Ok(());
        }

        let rich_value_images = self.parse_rich_value_images()?;

        for (idx, sheet) in self.sheets.clone().iter().enumerate() {
            let section_result = self.parse_sheet_as_section(idx, sheet, &rich_value_images);

            match section_result {
                Ok(section) => {
                    if f(crate::streaming::ParseEvent::SectionParsed(&section)).is_break() {
                        return Ok(());
                    }
                }
                Err(e) => {
                    if opts.lenient {
                        if f(crate::streaming::ParseEvent::SectionFailed {
                            index: idx,
                            error: e,
                        })
                        .is_break()
                        {
                            return Ok(());
                        }
                    } else {
                        return Err(e);
                    }
                }
            }
        }

        if f(crate::streaming::ParseEvent::DocumentEnd).is_break() {
            return Ok(());
        }

        if opts.extract_resources {
            for (id, resource) in dummy_doc.resources {
                let name = resource.filename.clone().unwrap_or(id);
                if f(crate::streaming::ParseEvent::ResourceExtracted {
                    name,
                    data: resource.data,
                })
                .is_break()
                {
                    return Ok(());
                }
            }
        }

        Ok(())
    }

    /// Parse a single sheet into a Section.
    fn parse_sheet_as_section(
        &self,
        idx: usize,
        sheet: &SheetInfo,
        rich_value_images: &HashMap<u32, String>,
    ) -> Result<Section> {
        let mut section = Section::new(idx);
        section.name = Some(sheet.name.clone());
        section.visibility = sheet.visibility;

        if let Some(target) = self.relationships.get(&sheet.rel_id) {
            let sheet_path = if let Some(stripped) = target.strip_prefix('/') {
                stripped.to_string()
            } else {
                format!("xl/{}", target)
            };

            if let Some(xml) = self.container.read_xml_optional(&sheet_path)? {
                let sheet_dir = sheet_path.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
                let sheet_rels = self.read_optional_relationships_for_part(&sheet_path)?;
                let hyperlink_map = Self::parse_hyperlinks(&xml, &sheet_rels);
                let comment_map =
                    Self::find_and_parse_comments(&self.container, &sheet_rels, sheet_dir)?;
                let table_filters = self.table_filters(&sheet_rels, sheet_dir)?;
                let table = self.parse_sheet(
                    &xml,
                    &hyperlink_map,
                    &comment_map,
                    rich_value_images,
                    table_filters,
                )?;
                section.add_block(Block::Table(table));

                // The sheet's background picture (`<picture r:id>`), drawn behind the cells.
                section.background_image = sheet_picture_rel(&xml)
                    .and_then(|id| sheet_rels.get(&id))
                    .map(|(_, target)| {
                        let path = Self::resolve_relative_path(sheet_dir, target);
                        path.rsplit('/').next().unwrap_or(&path).to_string()
                    });

                let (blocks, unread) = self.parse_sheet_drawings(&sheet_path)?;
                for block in blocks {
                    section.add_block(block);
                }
                section.unread_objects = unread;
            }
        }

        Ok(section)
    }

    /// Parse metadata from docProps/core.xml.
    fn parse_metadata(&self) -> Result<Metadata> {
        // Use shared metadata parsing from container
        let mut meta = self.container.parse_core_metadata()?;
        // Set sheet count
        meta.page_count = Some(self.sheets.len() as u32);
        Ok(meta)
    }

    /// Parse what a worksheet says of its grid apart from the cells: the merged ranges
    /// (`<mergeCell ref="A1:C3">`), the hidden columns (`<col min max hidden>`) and the rows its
    /// filter covers. A table part has only the last.
    fn parse_layout(xml: &str) -> (Vec<MergeRange>, Unshown) {
        let mut merges = Vec::new();
        let mut unshown = Unshown::default();
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);

        let mut buf = Vec::new();
        // The views other users keep of the sheet have filters of their own, not in force here.
        let mut in_custom_views = false;
        let mut seen_view = false;
        // The rows of the filter being read, and whether it is inside a column's criteria.
        let mut filter: Option<(u32, u32)> = None;
        let mut in_filter_column = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(
                    ref event @ (quick_xml::events::Event::Start(ref e)
                    | quick_xml::events::Event::Empty(ref e)),
                ) => {
                    let opens = matches!(event, quick_xml::events::Event::Start(_));
                    match e.name().local_name().as_ref() {
                        "mergeCell" => merges.extend(ref_range(e)),
                        "col" if flag(e, "hidden") => {
                            let number = |name| {
                                e.attributes()
                                    .flatten()
                                    .find(|a| a.key.as_ref() == name)
                                    .and_then(|a| a.value.parse::<u32>().ok())
                            };
                            if let (Some(min), Some(max)) = (number("min"), number("max")) {
                                unshown.columns.push((min, max));
                            }
                        }
                        "customSheetViews" => in_custom_views = opens,
                        // §18.3.1.87: the view of the first window, where there are several.
                        "sheetView" if !seen_view => {
                            seen_view = true;
                            unshown.zeros = e.attributes().flatten().any(|a| {
                                a.key.as_ref() == "showZeros"
                                    && matches!(a.value.as_ref(), "0" | "false")
                            });
                        }
                        "autoFilter" if !in_custom_views => {
                            filter = ref_range(e).map(|r| (r.top + 1, r.bottom));
                        }
                        "filterColumn" => in_filter_column = opens,
                        // Any criterion puts the filter in force; a column without one only has
                        // its button changed.
                        name if in_filter_column && name != "extLst" => {
                            unshown.filtered.extend(filter.take());
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => match e.name().local_name().as_ref() {
                    "customSheetViews" => in_custom_views = false,
                    "autoFilter" => filter = None,
                    "filterColumn" => in_filter_column = false,
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }

        (merges, unshown)
    }

    /// The rows under the filters of a sheet's tables. A table's filter is kept in the table's
    /// own part.
    fn table_filters(
        &self,
        sheet_rels: &HashMap<String, (String, String)>,
        sheet_dir: &str,
    ) -> Result<Vec<(u32, u32)>> {
        let mut filtered = Vec::new();
        for (rel_type, target) in sheet_rels.values() {
            if !rel_type.ends_with("/table") {
                continue;
            }
            let path = Self::resolve_relative_path(sheet_dir, target);
            if let Some(xml) = self.container.read_xml_optional(&path)? {
                filtered.extend(Self::parse_layout(&xml).1.filtered);
            }
        }
        Ok(filtered)
    }

    /// Parse a cell reference like `"A1"` into `(0-based column, 1-based row)`.
    ///
    /// ECMA-376 writes a reference as column letters then row digits, within the sheet:
    /// columns `A`..`XFD` (16 384) and rows 1..1 048 576. Anything else is no position --
    /// the cell takes the next column -- rather than a column number computed from it: the
    /// letters of a long attribute overflowed the column, and a column far past the sheet
    /// would make the row fill every column up to it.
    fn parse_cell_ref(cell_ref: &str) -> Option<(u32, u32)> {
        const MAX_COLUMNS: u32 = 16_384;
        const MAX_ROWS: u32 = 1_048_576;

        let digits = cell_ref.find(|c: char| c.is_ascii_digit())?;
        let (letters, row) = cell_ref.split_at(digits);
        if letters.is_empty()
            || letters.len() > 3
            || !letters.bytes().all(|b| b.is_ascii_alphabetic())
        {
            return None;
        }
        if !row.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }

        // Column letters in bijective base 26: A = 1, ..., Z = 26, AA = 27, ...
        let col = letters.bytes().fold(0u32, |col, b| {
            col * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)
        });
        let row: u32 = row.parse().ok()?;
        if col > MAX_COLUMNS || !(1..=MAX_ROWS).contains(&row) {
            return None;
        }
        Some((col - 1, row))
    }

    /// Parse a worksheet XML into a table.
    ///
    /// `hyperlink_map` maps uppercase cell references (e.g. "A1") to URLs.
    /// When a cell matches, all its TextRuns get the hyperlink URL set.
    ///
    /// `comment_map` maps uppercase cell references (e.g. "A1") to comment text.
    /// A comment goes to its cell, and one on a cell the sheet does not write gets that cell.
    fn parse_sheet(
        &self,
        xml: &str,
        hyperlink_map: &HashMap<String, String>,
        comment_map: &HashMap<String, String>,
        rich_value_images: &HashMap<u32, String>,
        table_filters: Vec<(u32, u32)>,
    ) -> Result<Table> {
        // First pass: what comes after the cells but bears on them.
        let (merges, mut unshown) = Self::parse_layout(xml);
        unshown.filtered.extend(table_filters);
        let comments = comment_map
            .iter()
            .filter_map(|(at, text)| {
                let (col, row) = Self::parse_cell_ref(at)?;
                Some(((row, col), text.clone()))
            })
            .collect();
        let hides_zeros = unshown.zeros;
        let mut sheet = SheetTableBuilder::new(merges, comments, unshown);
        let mut reader = crate::decode::reader_for(xml);
        // IMPORTANT: Don't trim text - preserve whitespace from xml:space="preserve" elements
        // Excel cell values may contain significant leading/trailing spaces
        reader.config_mut().trim_text(false);

        let mut buf = Vec::new();
        let mut in_row = false;
        let mut in_cell = false;
        let mut in_value = false;
        let mut in_phonetic = false;
        let mut current_cell_type: Option<String> = None;
        let mut current_cell_ref: Option<String> = None;
        let mut current_cell_style: Option<usize> = None;
        let mut current_cell_vm: Option<u32> = None;
        let mut current_cell_value = String::new();
        // A formula, and the value that was calculated for it, if the file keeps one.
        let (mut has_formula, mut has_value) = (false, false);

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "row" => {
                            in_row = true;
                            sheet.start_row(
                                e.attributes()
                                    .flatten()
                                    .find(|a| a.key.as_ref() == "r")
                                    .and_then(|a| a.value.parse().ok()),
                            );
                            if flag(e, "hidden") {
                                sheet.hide_row();
                            }
                        }
                        "c" if in_row => {
                            in_cell = true;
                            (has_formula, has_value) = (false, false);
                            current_cell_type = None;
                            current_cell_ref = None;
                            current_cell_style = None;
                            current_cell_vm = None;
                            current_cell_value.clear();
                            Self::parse_cell_attributes(
                                e,
                                &mut current_cell_type,
                                &mut current_cell_ref,
                                &mut current_cell_style,
                                &mut current_cell_vm,
                            );
                        }
                        "v" if in_cell => {
                            in_value = true;
                            has_value = true;
                        }
                        "f" if in_cell => has_formula = true,
                        // How the text is read aloud (ECMA-376 Part 1, 18.4.6), not the text.
                        "rPh" => in_phonetic = true,
                        "t" if in_cell && !in_phonetic => {
                            // Inline string
                            in_value = true;
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "c" if in_row => {
                            current_cell_type = None;
                            current_cell_ref = None;
                            current_cell_style = None;
                            current_cell_vm = None;
                            current_cell_value.clear();
                            Self::parse_cell_attributes(
                                e,
                                &mut current_cell_type,
                                &mut current_cell_ref,
                                &mut current_cell_style,
                                &mut current_cell_vm,
                            );

                            let mut cell = self.build_sheet_cell(
                                &current_cell_value,
                                current_cell_type.as_deref(),
                                current_cell_style,
                                current_cell_ref.as_deref(),
                                BuildSheetCellContext {
                                    hyperlink_map,
                                    is_header: sheet.in_first_row(),
                                    hides_zeros,
                                },
                            )?;
                            Self::attach_rich_value_image(
                                &mut cell,
                                current_cell_vm,
                                current_cell_type.as_deref(),
                                rich_value_images,
                            );

                            sheet.place(
                                cell,
                                current_cell_ref.as_deref().and_then(Self::parse_cell_ref),
                            );

                            current_cell_ref = None;
                        }
                        "v" if in_cell => has_value = true,
                        // A formula shared with another cell, which writes it.
                        "f" if in_cell => has_formula = true,
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Text(ref e)) if in_value => {
                    let text = crate::decode::decode_text_lossy(e);
                    current_cell_value.push_str(&text);
                }
                // quick-xml 0.40+ splits entity refs out of Text; without this
                // arm a cell value like "A &amp; B" or an in-cell "&#10;" break
                // would silently lose the entity.
                Ok(quick_xml::events::Event::GeneralRef(ref e)) if in_value => {
                    current_cell_value.push_str(&resolve_general_ref(e));
                }
                Ok(quick_xml::events::Event::End(ref e)) => match e.name().local_name().as_ref() {
                    "row" => {
                        sheet.end_row();
                        in_row = false;
                    }
                    "c" => {
                        // Collapse CR that re-entered via &#13;/&#xD; refs (Excel
                        // in-cell breaks). A CRLF pair arrives as two refs, so
                        // normalize the whole accumulated value once here.
                        let cell_value =
                            normalize_line_endings(Cow::Borrowed(&current_cell_value)).into_owned();
                        let mut cell = self.build_sheet_cell(
                            &cell_value,
                            current_cell_type.as_deref(),
                            current_cell_style,
                            current_cell_ref.as_deref(),
                            BuildSheetCellContext {
                                hyperlink_map,
                                is_header: sheet.in_first_row(),
                                hides_zeros,
                            },
                        )?;
                        Self::attach_rich_value_image(
                            &mut cell,
                            current_cell_vm,
                            current_cell_type.as_deref(),
                            rich_value_images,
                        );
                        // An empty value is one only of a formula whose result is text.
                        let calculated = has_value
                            && (!cell_value.is_empty()
                                || current_cell_type.as_deref() == Some("str"));
                        cell.uncalculated = has_formula && !calculated;

                        sheet.place(
                            cell,
                            current_cell_ref.as_deref().and_then(Self::parse_cell_ref),
                        );

                        in_cell = false;
                        current_cell_ref = None;
                        current_cell_vm = None;
                    }
                    "v" | "t" => {
                        in_value = false;
                    }
                    "rPh" => in_phonetic = false,
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(sheet.finish())
    }

    fn parse_cell_attributes(
        e: &quick_xml::events::BytesStart<'_>,
        current_cell_type: &mut Option<String>,
        current_cell_ref: &mut Option<String>,
        current_cell_style: &mut Option<usize>,
        current_cell_vm: &mut Option<u32>,
    ) {
        for attr in e.attributes().flatten() {
            match attr.key.as_ref() {
                "t" => {
                    *current_cell_type = Some(attr.value.to_string());
                }
                "r" => {
                    *current_cell_ref = Some(attr.value.to_uppercase());
                }
                "s" => {
                    *current_cell_style = attr.value.parse().ok();
                }
                "vm" => {
                    *current_cell_vm = attr.value.parse().ok();
                }
                _ => {}
            }
        }
    }

    fn build_sheet_cell(
        &self,
        current_cell_value: &str,
        current_cell_type: Option<&str>,
        current_cell_style: Option<usize>,
        current_cell_ref: Option<&str>,
        context: BuildSheetCellContext<'_>,
    ) -> Result<Cell> {
        let value =
            self.resolve_cell_value(current_cell_value, current_cell_type, current_cell_style)?;
        let value = if context.hides_zeros {
            value.without_zero()
        } else {
            value
        };

        let hyperlink_url = current_cell_ref
            .and_then(|r| context.hyperlink_map.get(r))
            .cloned();

        let mut text_run = TextRun::plain(&value.text);
        if let Some(url) = hyperlink_url {
            text_run.hyperlink = Some(url);
        }

        Ok(Cell {
            content: vec![Paragraph {
                runs: vec![text_run],
                ..Default::default()
            }],
            is_header: context.is_header,
            is_error: value.is_error,
            number: value.number,
            displayed: value.displayed,
            ..Cell::new()
        })
    }

    /// What a cell holds, by its type and style.
    fn resolve_cell_value(
        &self,
        value: &str,
        cell_type: Option<&str>,
        style_index: Option<usize>,
    ) -> Result<CellValue> {
        let format = style_index
            .map(|i| self.styles.number_format(i))
            .unwrap_or(NumberFormat::general());
        // White space round a number is no part of it (XML Schema collapses it); round a text it is.
        let value = match cell_type {
            Some("str" | "inlineStr") => value,
            _ => value.trim(),
        };
        let text = match cell_type {
            // A cell with a format and no value.
            Some("s") if value.is_empty() => Ok(String::new()),
            Some("s") => value
                .parse::<usize>()
                .ok()
                .and_then(|idx| self.shared_strings.get(idx))
                .map(str::to_string)
                .ok_or_else(|| {
                    Error::InvalidData(format!("shared string index out of range: {value}"))
                }),
            Some("b") => {
                let shown = if value == "1" { "TRUE" } else { "FALSE" };
                return Ok(shown.to_string().into());
            }
            Some("e") => {
                // Error
                return Ok(CellValue {
                    is_error: true,
                    ..CellValue::from(value.to_string())
                });
            }
            Some("str") | Some("inlineStr") => Ok(decode_xstring(value)),
            _ => {
                // Number or general: the format says what the number is.
                let Some(number) = value.parse::<f64>().ok().filter(|n| n.is_finite()) else {
                    return Ok(value.to_string().into());
                };
                return Ok(CellValue::number(number, value, format, self.date1904));
            }
        };
        text.map(|text| CellValue::text(text, format))
    }

    /// Parse `<hyperlinks>` section from worksheet XML and resolve URLs via sheet rels.
    ///
    /// Returns a map of uppercase cell reference (e.g. "A1") to URL string.
    fn parse_hyperlinks(
        xml: &str,
        sheet_rels: &HashMap<String, (String, String)>,
    ) -> HashMap<String, String> {
        let mut hyperlinks = HashMap::new();
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();
        let mut in_hyperlinks = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "hyperlinks" => {
                            in_hyperlinks = true;
                        }
                        "hyperlink" if in_hyperlinks => {
                            Self::collect_hyperlink_attrs(e, sheet_rels, &mut hyperlinks);
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e))
                    if in_hyperlinks && e.name().local_name().as_ref() == "hyperlink" =>
                {
                    Self::collect_hyperlink_attrs(e, sheet_rels, &mut hyperlinks);
                }
                Ok(quick_xml::events::Event::End(ref e))
                    if e.name().local_name().as_ref() == "hyperlinks" =>
                {
                    break; // Done with hyperlinks section
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buf.clear();
        }

        hyperlinks
    }

    /// Extract cell ref and r:id from a `<hyperlink>` element and insert into map.
    fn collect_hyperlink_attrs(
        e: &quick_xml::events::BytesStart<'_>,
        sheet_rels: &HashMap<String, (String, String)>,
        hyperlinks: &mut HashMap<String, String>,
    ) {
        let mut cell_ref = String::new();
        let mut r_id = String::new();

        for attr in e.attributes().flatten() {
            match attr.key.local_name().as_ref() {
                "ref" => {
                    cell_ref = attr.value.to_uppercase();
                }
                "id" => {
                    r_id = attr.value.to_string();
                }
                _ => {}
            }
        }

        if !cell_ref.is_empty() && !r_id.is_empty() {
            if let Some((rel_type, target)) = sheet_rels.get(&r_id) {
                if rel_type.contains("hyperlink") {
                    hyperlinks.insert(cell_ref, target.clone());
                }
            }
        }
    }

    /// Parse comments XML and return a map of uppercase cell reference to comment text.
    ///
    /// The XML structure is:
    /// ```xml
    /// <comments>
    ///   <commentList>
    ///     <comment ref="A1" authorId="0">
    ///       <text><r><t>Comment text</t></r></text>
    ///     </comment>
    ///   </commentList>
    /// </comments>
    /// ```
    fn parse_comments_xml(xml: &str) -> HashMap<String, String> {
        let mut comments = HashMap::new();
        let mut reader = crate::decode::reader_for(xml);
        // Preserve whitespace inside <t>: quick-xml 0.40+ fragments a single <t>
        // into Text/GeneralRef events, and trimming each fragment would drop the
        // spaces adjacent to an entity ("Bad &bogus; comment" → "Bad&bogus;comment").
        // Inter-element indentation is already excluded by the `in_t` guard.
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();

        let mut in_comment = false;
        let mut in_text = false;
        let mut in_t = false;
        let mut in_phonetic = false;
        let mut current_ref = String::new();
        let mut current_text = String::new();

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    let local = e.name().local_name();
                    match local.as_ref() {
                        "comment" => {
                            in_comment = true;
                            current_ref.clear();
                            current_text.clear();
                            for attr in e.attributes().flatten() {
                                if attr.key.as_ref() == "ref" {
                                    current_ref = attr.value.to_uppercase();
                                }
                            }
                        }
                        "text" if in_comment => {
                            in_text = true;
                        }
                        // How the text is read aloud (ECMA-376 Part 1, 18.4.6), not the text.
                        "rPh" => in_phonetic = true,
                        "t" if in_text && !in_phonetic => in_t = true,
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Text(ref e)) if in_t => {
                    current_text.push_str(&crate::decode::decode_text_lossy(e));
                }
                Ok(quick_xml::events::Event::GeneralRef(ref e)) if in_t => {
                    current_text.push_str(&resolve_general_ref(e));
                }
                Ok(quick_xml::events::Event::End(ref e)) => {
                    let local = e.name().local_name();
                    match local.as_ref() {
                        "comment" => {
                            if !current_ref.is_empty() && !current_text.is_empty() {
                                let text = decode_xstring(&current_text);
                                comments.insert(current_ref.clone(), text);
                            }
                            in_comment = false;
                            in_text = false;
                            in_t = false;
                        }
                        "text" => {
                            in_text = false;
                        }
                        "rPh" => in_phonetic = false,
                        "t" => {
                            in_t = false;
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

        comments
    }

    /// Find the comments file for a sheet via its relationships, read it, and parse.
    ///
    /// A missing comments part is treated as "no comments", but malformed
    /// content surfaces as `Error::Encoding` / other read errors so corruption
    /// is never silently dropped.
    fn find_and_parse_comments(
        container: &OoxmlContainer,
        sheet_rels: &HashMap<String, (String, String)>,
        sheet_dir: &str,
    ) -> Result<HashMap<String, String>> {
        let mut comments = HashMap::new();
        for (rel_type, target) in sheet_rels.values() {
            if !rel_type.contains("comments") {
                continue;
            }
            let comments_path = Self::resolve_relative_path(sheet_dir, target);
            if let Some(comments_xml) = container.read_xml_optional(&comments_path)? {
                comments = Self::parse_comments_xml(&comments_xml);
                break;
            }
        }
        // A thread says what its cell's ordinary comment repeats after a notice.
        for (rel_type, target) in sheet_rels.values() {
            if !rel_type.ends_with("/threadedComment") {
                continue;
            }
            let path = Self::resolve_relative_path(sheet_dir, target);
            if let Some(xml) = container.read_xml_optional(&path)? {
                let persons = threaded::read_persons(container)?;
                comments.extend(threaded::read_threads(&xml, &persons)?);
            }
        }
        Ok(comments)
    }

    /// Parse the pictures and the text of the diagrams of a sheet's drawings, and count the
    /// objects in them that are not read.
    ///
    /// Follows the OOXML relationship chain:
    /// 1. sheet rels → find drawing relationship → drawing XML path
    /// 2. drawing rels → rId → media filename mapping
    /// 3. drawing XML → xdr:pic > xdr:blipFill > a:blip r:embed → rId
    fn parse_sheet_drawings(&self, sheet_path: &str) -> Result<(Vec<Block>, usize)> {
        // Step 1: Parse sheet-level rels to find drawing target
        let sheet_rels = self.read_optional_relationships_for_part(sheet_path)?;

        // Find drawing relationships (Type contains "drawing")
        let sheet_dir = sheet_path.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
        let mut blocks = Vec::new();
        let mut unread = 0;

        for (rel_type, target) in sheet_rels.values() {
            if !rel_type.contains("drawing") {
                continue;
            }

            // Resolve the drawing path relative to the sheet directory
            let drawing_path = Self::resolve_relative_path(sheet_dir, target);

            // Step 2: Parse drawing rels for rId → media filename mapping
            let drawing_dir = drawing_path.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
            let drawing_rels = self.read_optional_relationships_for_part(&drawing_path)?;
            let images = drawing_rels
                .iter()
                .filter(|(_, (t, _))| t.contains("image"))
                .map(|(id, (_, tgt))| {
                    let resolved = Self::resolve_relative_path(drawing_dir, tgt);
                    let filename = resolved.rsplit('/').next().unwrap_or(&resolved).to_string();
                    (id.clone(), filename)
                })
                .collect::<HashMap<String, String>>();

            // Step 3: Parse drawing XML for pic elements with a:blip references.
            // Missing drawing XML is OK; malformed bytes must surface.
            if let Some(xml) = self.container.read_xml_optional(&drawing_path)? {
                if let Ok(images) = Self::parse_drawing_images(&xml, &images) {
                    blocks.extend(images);
                }
                unread += crate::drawing::unread_objects(&xml, false);
                let hidden = crate::drawing::hidden_objects(&xml);
                for (at, id) in crate::diagrams::diagram_refs(&xml) {
                    let part = drawing_rels
                        .get(&id)
                        .filter(|(rel_type, _)| rel_type.ends_with("/diagramData"))
                        .map(|(_, target)| Self::resolve_relative_path(drawing_dir, target));
                    let items = crate::diagrams::read_diagram(&self.container, part.as_deref());
                    let is_hidden = hidden.iter().any(|&(start, end)| start < at && at <= end);
                    unread += usize::from(items.is_none() && !is_hidden);
                    for item in items.unwrap_or_default() {
                        let block = Block::Paragraph(item);
                        blocks.push(if is_hidden {
                            block.into_hidden()
                        } else {
                            block
                        });
                    }
                }
            }
        }

        Ok((blocks, unread))
    }

    /// Build the _rels path for a given part path.
    /// e.g., "xl/worksheets/sheet1.xml" → "xl/worksheets/_rels/sheet1.xml.rels"
    #[cfg(test)]
    fn rels_path_for(part_path: &str) -> String {
        if let Some((dir, file)) = part_path.rsplit_once('/') {
            format!("{}/_rels/{}.rels", dir, file)
        } else {
            format!("_rels/{}.rels", part_path)
        }
    }

    fn read_optional_relationships_for_part(
        &self,
        part_path: &str,
    ) -> Result<HashMap<String, (String, String)>> {
        self.container
            .read_optional_relationships_for_part(part_path)
            .map(|rels| rels.into_type_targets_by_id())
    }

    /// Resolve "Place in Cell" (rich-value) images to a `vm` → media-filename map.
    ///
    /// Excel stores in-cell images as error cells (`t="e" vm="N"` with a
    /// `#VALUE!` placeholder) whose real content lives in a chain of
    /// workbook-level parts:
    ///
    /// 1. `xl/metadata.xml` — `vm` (1-based) → valueMetadata bk → rc[@v] →
    ///    futureMetadata\[XLRICHVALUE\] bk → `xlrd:rvb[@i]` = rich-value index
    /// 2. `xl/richData/rdrichvaluestructure.xml` — structure key order; the
    ///    `_rvRel:LocalImageIdentifier` key position selects the `<v>` slot
    /// 3. `xl/richData/rdrichvalue.xml` — rich value `<rv s="…">` with `<v>`
    ///    values; the selected slot is an index into richValueRel
    /// 4. `xl/richData/richValueRel.xml` + its rels — index → r:id → media path
    ///
    /// Any missing link in the chain yields an empty map (graceful
    /// degradation for foreign producers); malformed XML surfaces as an error.
    fn parse_rich_value_images(&self) -> Result<HashMap<u32, String>> {
        let wb_rels = self.read_optional_relationships_for_part("xl/workbook.xml")?;
        let part_by_type = |suffix: &str| -> Option<String> {
            wb_rels
                .values()
                .find(|(rel_type, _)| rel_type.ends_with(suffix))
                .map(|(_, target)| Self::resolve_relative_path("xl", target))
        };

        let (Some(metadata_path), Some(rv_path), Some(structure_path), Some(rel_path)) = (
            part_by_type("/sheetMetadata"),
            part_by_type("/rdRichValue"),
            part_by_type("/rdRichValueStructure"),
            part_by_type("/richValueRel"),
        ) else {
            return Ok(HashMap::new());
        };
        let (Some(metadata_xml), Some(rv_xml), Some(structure_xml), Some(rel_xml)) = (
            self.container.read_xml_optional(&metadata_path)?,
            self.container.read_xml_optional(&rv_path)?,
            self.container.read_xml_optional(&structure_path)?,
            self.container.read_xml_optional(&rel_path)?,
        ) else {
            return Ok(HashMap::new());
        };

        let vm_to_rv = Self::parse_value_metadata(&metadata_xml)?;
        let image_key_positions = Self::parse_rich_value_structures(&structure_xml)?;
        let rich_values = Self::parse_rich_values(&rv_xml)?;
        let rel_ids = Self::parse_rich_value_rel_ids(&rel_xml)?;
        let rel_targets = self
            .read_optional_relationships_for_part(&rel_path)?
            .into_iter()
            .map(|(id, (_, target))| (id, target))
            .collect::<HashMap<_, _>>();

        let mut result = HashMap::new();
        for (vm, rv_index) in vm_to_rv {
            let Some((structure_index, values)) = rich_values.get(rv_index) else {
                continue;
            };
            let Some(&Some(key_pos)) = image_key_positions.get(*structure_index) else {
                continue;
            };
            let Some(rel_index) = values.get(key_pos).and_then(|v| v.parse::<usize>().ok()) else {
                continue;
            };
            let Some(target) = rel_ids.get(rel_index).and_then(|id| rel_targets.get(id)) else {
                continue;
            };
            let filename = target.rsplit('/').next().unwrap_or(target).to_string();
            result.insert(vm, filename);
        }

        Ok(result)
    }

    /// Parse `xl/metadata.xml` into a `vm` (1-based) → rich-value-index map.
    fn parse_value_metadata(xml: &str) -> Result<HashMap<u32, usize>> {
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        let mut metadata_type_names: Vec<String> = Vec::new();
        let mut future_rvb: Vec<usize> = Vec::new(); // futureMetadata bk order → rvb i
        let mut value_rcs: Vec<(u32, usize)> = Vec::new(); // valueMetadata bk order → (rc t, rc v)
        let mut in_future_xlrichvalue = false;
        let mut in_value_metadata = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e))
                | Ok(quick_xml::events::Event::Empty(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "metadataType" => {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "name" {
                                    metadata_type_names.push(attr.value.to_string());
                                }
                            }
                        }
                        "futureMetadata" => {
                            in_future_xlrichvalue = e.attributes().flatten().any(|attr| {
                                attr.key.local_name().as_ref() == "name"
                                    && attr.value.as_ref() == "XLRICHVALUE"
                            });
                        }
                        "rvb" if in_future_xlrichvalue => {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "i" {
                                    if let Ok(i) = attr.value.parse::<usize>() {
                                        future_rvb.push(i);
                                    }
                                }
                            }
                        }
                        "valueMetadata" => in_value_metadata = true,
                        "rc" if in_value_metadata => {
                            let mut t = None;
                            let mut v = None;
                            for attr in e.attributes().flatten() {
                                match attr.key.local_name().as_ref() {
                                    "t" => t = attr.value.parse().ok(),
                                    "v" => v = attr.value.parse().ok(),
                                    _ => {}
                                }
                            }
                            if let (Some(t), Some(v)) = (t, v) {
                                value_rcs.push((t, v));
                            }
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => match e.name().local_name().as_ref() {
                    "futureMetadata" => in_future_xlrichvalue = false,
                    "valueMetadata" => in_value_metadata = false,
                    _ => {}
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(Error::xml_parse_with_context(e.to_string(), "metadata")),
                _ => {}
            }
            buf.clear();
        }

        // rc[@t] is a 1-based index into metadataTypes; only XLRICHVALUE
        // records reference rich values.
        let xlrichvalue_type = metadata_type_names
            .iter()
            .position(|n| n == "XLRICHVALUE")
            .map(|p| (p + 1) as u32);

        let mut map = HashMap::new();
        if let Some(rv_type) = xlrichvalue_type {
            for (idx, (t, v)) in value_rcs.iter().enumerate() {
                if *t == rv_type {
                    if let Some(&rv_index) = future_rvb.get(*v) {
                        map.insert((idx + 1) as u32, rv_index);
                    }
                }
            }
        }
        Ok(map)
    }

    /// Parse `rdrichvaluestructure.xml`: per structure (in order), the
    /// position of the `_rvRel:LocalImageIdentifier` key, if any.
    fn parse_rich_value_structures(xml: &str) -> Result<Vec<Option<usize>>> {
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        let mut structures: Vec<Option<usize>> = Vec::new();
        let mut current_key_index = 0usize;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e))
                | Ok(quick_xml::events::Event::Empty(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "s" => {
                            structures.push(None);
                            current_key_index = 0;
                        }
                        "k" => {
                            let is_image_key = e.attributes().flatten().any(|attr| {
                                attr.key.local_name().as_ref() == "n"
                                    && attr.value.as_ref() == "_rvRel:LocalImageIdentifier"
                            });
                            if is_image_key {
                                if let Some(last) = structures.last_mut() {
                                    *last = Some(current_key_index);
                                }
                            }
                            current_key_index += 1;
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => {
                    return Err(Error::xml_parse_with_context(
                        e.to_string(),
                        "rdrichvaluestructure",
                    ))
                }
                _ => {}
            }
            buf.clear();
        }

        Ok(structures)
    }

    /// Parse `rdrichvalue.xml`: ordered rich values as (structure index, v slots).
    fn parse_rich_values(xml: &str) -> Result<Vec<(usize, Vec<String>)>> {
        let mut reader = crate::decode::reader_for(xml);
        // Preserve intra-<v> whitespace so entity-adjacent spaces survive
        // quick-xml 0.40+ fragmentation; the `in_v` guard already excludes
        // inter-element indentation.
        reader.config_mut().trim_text(false);
        let mut buf = Vec::new();

        let mut values: Vec<(usize, Vec<String>)> = Vec::new();
        let mut in_v = false;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    match e.name().local_name().as_ref() {
                        "rv" => {
                            let mut s = 0usize;
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "s" {
                                    s = attr.value.parse().unwrap_or(0);
                                }
                            }
                            values.push((s, Vec::new()));
                        }
                        "v" => {
                            in_v = true;
                            if let Some((_, slots)) = values.last_mut() {
                                slots.push(String::new());
                            }
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Text(ref e)) if in_v => {
                    if let Some(slot) = values.last_mut().and_then(|(_, s)| s.last_mut()) {
                        slot.push_str(&crate::decode::decode_text_lossy(e));
                    }
                }
                Ok(quick_xml::events::Event::GeneralRef(ref e)) if in_v => {
                    if let Some(slot) = values.last_mut().and_then(|(_, s)| s.last_mut()) {
                        slot.push_str(&resolve_general_ref(e));
                    }
                }
                Ok(quick_xml::events::Event::End(ref e))
                    if e.name().local_name().as_ref() == "v" =>
                {
                    in_v = false;
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(Error::xml_parse_with_context(e.to_string(), "rdrichvalue")),
                _ => {}
            }
            buf.clear();
        }

        Ok(values)
    }

    /// Parse `richValueRel.xml`: ordered relationship IDs.
    fn parse_rich_value_rel_ids(xml: &str) -> Result<Vec<String>> {
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        let mut ids = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e))
                | Ok(quick_xml::events::Event::Empty(ref e))
                    if e.name().local_name().as_ref() == "rel" =>
                {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == "id" {
                            ids.push(attr.value.to_string());
                        }
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(Error::xml_parse_with_context(e.to_string(), "richValueRel")),
                _ => {}
            }
            buf.clear();
        }
        Ok(ids)
    }

    /// Attach a resolved rich-value image to a finished cell.
    ///
    /// The `#VALUE!` placeholder of an error-typed cell is what Excel shows
    /// without rich-value support; the image is the real content, so the
    /// placeholder runs are dropped.
    fn attach_rich_value_image(
        cell: &mut Cell,
        vm: Option<u32>,
        cell_type: Option<&str>,
        rich_value_images: &HashMap<u32, String>,
    ) {
        let Some(filename) = vm.and_then(|v| rich_value_images.get(&v)) else {
            return;
        };
        if cell_type == Some("e") {
            for para in &mut cell.content {
                para.runs.clear();
            }
        }
        let image = InlineImage {
            resource_id: filename.clone(),
            alt_text: None,
            width: None,
            height: None,
            hidden: false,
        };
        match cell.content.first_mut() {
            Some(para) => para.images.push(image),
            None => cell.content.push(Paragraph {
                images: vec![image],
                ..Default::default()
            }),
        }
    }

    /// Resolve a relative path (e.g., "../drawings/drawing1.xml") against a base directory.
    fn resolve_relative_path(base_dir: &str, relative: &str) -> String {
        if relative.starts_with('/') {
            return relative.trim_start_matches('/').to_string();
        }

        let mut parts: Vec<&str> = if base_dir.is_empty() {
            Vec::new()
        } else {
            base_dir.split('/').collect()
        };

        for segment in relative.split('/') {
            match segment {
                ".." => {
                    parts.pop();
                }
                "." | "" => {}
                s => parts.push(s),
            }
        }

        parts.join("/")
    }

    /// Parse a relationships XML file and return a map of id → (type, target).
    #[cfg(test)]
    fn parse_relationships(xml: &str) -> HashMap<String, (String, String)> {
        crate::container::parse_relationships_xml(xml, "worksheet relationships")
            .expect("worksheet relationships should parse in tests")
            .into_type_targets_by_id()
    }

    /// Parse drawing XML for pictures and picture-filled shapes and create Block::Image
    /// for each.
    ///
    /// A picture-filled shape is `xdr:sp > xdr:spPr > a:blipFill > a:blip[@r:embed]`; its
    /// text stays in the shape and is not read here.
    ///
    /// Structure: xdr:pic > xdr:nvPicPr > xdr:cNvPr[@name]
    ///            xdr:pic > xdr:blipFill > a:blip[@r:embed]
    ///            xdr:pic > xdr:spPr > a:xfrm > a:ext[@cx, @cy]
    fn parse_drawing_images(xml: &str, rels: &HashMap<String, String>) -> Result<Vec<Block>> {
        let mut images = Vec::new();
        let hidden = crate::drawing::hidden_objects(xml);
        let mut reader = crate::decode::reader_for(xml);
        reader.config_mut().trim_text(true);
        let mut buf = Vec::new();

        // A picture is an `xdr:pic`; a shape filled with a picture is an `xdr:sp` whose
        // `spPr` holds an `a:blipFill`. Both show the image where they sit on the sheet.
        let mut in_pic = false;
        let mut is_shape = false;
        let mut in_nvpicpr = false;
        let mut in_blipfill = false;
        let mut in_sppr = false;
        let mut current_name: Option<String> = None;
        let mut current_rel_id: Option<String> = None;
        let mut current_width: Option<u32> = None;
        let mut current_height: Option<u32> = None;

        loop {
            match reader.read_event_into(&mut buf) {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    let local_name = e.name().local_name();
                    match local_name.as_ref() {
                        "pic" | "sp" if !in_pic => {
                            in_pic = true;
                            is_shape = local_name.as_ref() == "sp";
                            in_sppr = false;
                            in_blipfill = false;
                            current_name = None;
                            current_rel_id = None;
                            current_width = None;
                            current_height = None;
                        }
                        "nvPicPr" | "nvSpPr" if in_pic => {
                            in_nvpicpr = true;
                        }
                        "cNvPr" if in_nvpicpr => {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "name" {
                                    current_name = Some(attr.value.to_string());
                                }
                            }
                        }
                        "blipFill" if in_pic && in_sppr == is_shape => {
                            in_blipfill = true;
                        }
                        "blip" if in_blipfill => {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "embed" {
                                    current_rel_id = Some(attr.value.to_string());
                                }
                            }
                        }
                        "spPr" if in_pic => {
                            in_sppr = true;
                        }
                        "ext" if in_sppr => {
                            for attr in e.attributes().flatten() {
                                match attr.key.local_name().as_ref() {
                                    "cx" => {
                                        if let Ok(cx) = attr.value.parse::<u32>() {
                                            current_width = Some(cx);
                                        }
                                    }
                                    "cy" => {
                                        if let Ok(cy) = attr.value.parse::<u32>() {
                                            current_height = Some(cy);
                                        }
                                    }
                                    _ => {}
                                }
                            }
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Empty(ref e)) => {
                    let local_name = e.name().local_name();
                    match local_name.as_ref() {
                        "cNvPr" if in_nvpicpr => {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "name" {
                                    current_name = Some(attr.value.to_string());
                                }
                            }
                        }
                        "blip" if in_blipfill => {
                            for attr in e.attributes().flatten() {
                                if attr.key.local_name().as_ref() == "embed" {
                                    current_rel_id = Some(attr.value.to_string());
                                }
                            }
                        }
                        "ext" if in_sppr => {
                            for attr in e.attributes().flatten() {
                                match attr.key.local_name().as_ref() {
                                    "cx" => {
                                        if let Ok(cx) = attr.value.parse::<u32>() {
                                            current_width = Some(cx);
                                        }
                                    }
                                    "cy" => {
                                        if let Ok(cy) = attr.value.parse::<u32>() {
                                            current_height = Some(cy);
                                        }
                                    }
                                    _ => {}
                                }
                            }
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::End(ref e)) => {
                    let local_name = e.name().local_name();
                    match local_name.as_ref() {
                        "pic" | "sp" if in_pic && (local_name.as_ref() == "sp") == is_shape => {
                            if let Some(rel_id) = current_rel_id.take() {
                                if let Some(filename) = rels.get(&rel_id) {
                                    let image = Block::Image {
                                        resource_id: filename.clone(),
                                        alt_text: current_name.take(),
                                        width: current_width.take(),
                                        height: current_height.take(),
                                    };
                                    let at = reader.buffer_position();
                                    images.push(
                                        if hidden
                                            .iter()
                                            .any(|&(start, end)| start < at && at <= end)
                                        {
                                            image.into_hidden()
                                        } else {
                                            image
                                        },
                                    );
                                }
                            }
                            in_pic = false;
                        }
                        "nvPicPr" | "nvSpPr" => {
                            in_nvpicpr = false;
                        }
                        "blipFill" => {
                            in_blipfill = false;
                        }
                        "spPr" => {
                            in_sppr = false;
                        }
                        _ => {}
                    }
                }
                Ok(quick_xml::events::Event::Eof) => break,
                Err(e) => return Err(e.into()),
                _ => {}
            }
            buf.clear();
        }

        Ok(images)
    }

    /// Extract resources (images, media) from the workbook.
    ///
    /// Every part under `xl/media/` is listed, keyed by file name, and annotated with what
    /// the drawings' pictures say about it: a picture's SVG original or HD Photo layer is a
    /// companion of the image the picture shows (see [`crate::drawing`]).
    fn extract_resources(&self, doc: &mut Document) -> Result<()> {
        for file in self.container.list_files() {
            if !file.starts_with("xl/media/") {
                continue;
            }
            if let Ok(data) = self.container.read_binary(&file) {
                let resource = Resource::from_part(&file, data);
                if let Some(name) = resource.filename.clone() {
                    doc.resources.insert(name, resource);
                }
            }
        }

        // Companion file → (role, primary file), kept only while no picture shows it.
        let mut companions: HashMap<String, (ResourceRole, String)> = HashMap::new();
        let mut shown: std::collections::HashSet<String> = std::collections::HashSet::new();
        for drawing in self.container.list_files_with_prefix("xl/drawings/") {
            if !drawing.ends_with(".xml") || drawing.contains("/_rels/") {
                continue;
            }
            let Some(xml) = self.container.read_xml_optional(&drawing)? else {
                continue;
            };
            let pictures = crate::drawing::scan_pictures(&xml);
            let rels = self
                .container
                .read_optional_relationships_for_part(&drawing)?;
            let file_of = |rel_id: &str| -> Option<String> {
                let rel = rels.get(rel_id)?;
                let path = OoxmlContainer::resolve_path(&drawing, &rel.target);
                Some(path.rsplit('/').next().unwrap_or(&path).to_string())
            };
            for rel_id in &pictures.referenced {
                let Some(name) = file_of(rel_id) else {
                    continue;
                };
                match pictures.companions.get(rel_id) {
                    Some((role, primary)) => {
                        if let Some(primary) = file_of(primary) {
                            companions.entry(name).or_insert((*role, primary));
                        }
                    }
                    None => {
                        if let Some(resource) = doc.resources.get_mut(&name) {
                            if resource.alt_text.is_none() {
                                resource.alt_text = pictures.alt_texts.get(rel_id).cloned();
                            }
                        }
                        shown.insert(name);
                    }
                }
            }
        }
        for (name, (role, primary)) in companions {
            if shown.contains(&name) {
                continue;
            }
            if let Some(resource) = doc.resources.get_mut(&name) {
                resource.role = role;
                resource.companion_of = Some(primary);
            }
        }

        Ok(())
    }

    /// Get a reference to the container.
    pub fn container(&self) -> &OoxmlContainer {
        &self.container
    }

    /// Get the number of sheets.
    pub fn sheet_count(&self) -> usize {
        self.sheets.len()
    }

    /// Get sheet names.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.sheets.iter().map(|s| s.name.as_str()).collect()
    }
}

/// Whether an element's boolean attribute is set (`xsd:boolean`).
fn flag(e: &quick_xml::events::BytesStart<'_>, name: &str) -> bool {
    e.attributes()
        .flatten()
        .find(|a| a.key.as_ref() == name)
        .is_some_and(|a| matches!(a.value.as_ref(), "1" | "true"))
}

/// The range of cells an element's `ref` names, `A1:C3`.
fn ref_range(e: &quick_xml::events::BytesStart<'_>) -> Option<MergeRange> {
    let attr = e.attributes().flatten().find(|a| a.key.as_ref() == "ref")?;
    let (start, end) = attr.value.split_once(':')?;
    let (start_col, start_row) = XlsxParser::parse_cell_ref(start)?;
    let (end_col, end_row) = XlsxParser::parse_cell_ref(end)?;
    Some(MergeRange {
        left: start_col.min(end_col),
        top: start_row.min(end_row),
        right: start_col.max(end_col),
        bottom: start_row.max(end_row),
    })
}

/// The relationship id of a worksheet's background picture (`<picture r:id="…"/>`).
fn sheet_picture_rel(xml: &str) -> Option<String> {
    let mut reader = crate::decode::reader_for(xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(quick_xml::events::Event::Empty(e)) | Ok(quick_xml::events::Event::Start(e))
                if e.name().local_name().as_ref() == "picture" =>
            {
                return e
                    .attributes()
                    .flatten()
                    .find(|a| a.key.local_name().as_ref() == "id")
                    .map(|a| crate::decode::attr_value(&a));
            }
            Ok(quick_xml::events::Event::Eof) | Err(_) => return None,
            _ => {}
        }
        buf.clear();
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn create_test_zip(entries: &[(&str, &str)]) -> Vec<u8> {
        let buf = Vec::new();
        let cursor = Cursor::new(buf);
        let mut zip = zip::ZipWriter::new(cursor);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (name, content) in entries {
            zip.start_file(*name, options).unwrap();
            zip.write_all(content.as_bytes()).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }

    fn test_parser() -> XlsxParser {
        let container = OoxmlContainer::from_bytes(create_test_zip(&[])).unwrap();
        XlsxParser {
            container,
            shared_strings: SharedStrings::default(),
            styles: Styles::default(),
            date1904: false,
            sheets: Vec::new(),
            relationships: HashMap::new(),
        }
    }

    #[test]
    fn test_parse_sheet_preserves_sparse_cell_positions() {
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>left</t></is></c>
                        <c r="C1" t="inlineStr"><is><t>right</t></is></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(table.rows.len(), 1);
        assert_eq!(table.rows[0].cells.len(), 3);
        assert_eq!(table.rows[0].cells[0].plain_text(), "left");
        assert_eq!(table.rows[0].cells[1].plain_text(), "");
        assert_eq!(table.rows[0].cells[2].plain_text(), "right");
    }

    #[test]
    fn test_parse_sheet_inline_string_entities_and_cr_refs() {
        // Inline-string cell exercising the cell-value loop's GeneralRef arm and
        // the flush-point CR normalization: entities decode, a CRLF pair encoded
        // as two &#13;&#10; refs collapses to a single LF.
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>a&#13;&#10;b &amp; c &bogus; d</t></is></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(table.rows[0].cells[0].plain_text(), "a\nb & c &bogus; d");
    }

    #[test]
    fn test_parse_sheet_stray_ampersand_in_skipped_element_does_not_abort() {
        // A raw `&` (ill-formed XML from a non-conforming producer) inside a
        // <f> formula — which the loop skips — must not abort the whole sheet.
        // reader_for enables allow_dangling_amp so tokenization degrades
        // gracefully instead of returning Err(IllFormed(UnclosedReference)).
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1"><f>IF(a&b,1,0)</f><v>5</v></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .expect("stray & must not abort parsing");
        assert_eq!(table.rows[0].cells[0].plain_text(), "5");
    }

    #[test]
    fn a_formula_without_a_result_is_marked() {
        // Writers that do not calculate leave the result out. A formula shared with another cell
        // has no text of its own, and one whose result is an empty text has an empty `v`.
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1"><f>SUM(B1:C1)</f></c>
                        <c r="B1"><f>C1</f><v></v></c>
                        <c r="C1"><f t="shared" si="0"/></c>
                        <c r="D1" t="str"><f>""</f><v></v></c>
                        <c r="E1"><f>1+1</f><v>2</v></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        let cells = &table.rows[0].cells;
        let marks: Vec<bool> = cells.iter().map(|c| c.uncalculated).collect();
        assert_eq!(marks, [true, true, true, false, false]);
        assert_eq!(cells[0].plain_text(), "");
        assert_eq!(
            (cells[4].plain_text().as_str(), cells[4].number),
            ("2", Some(2.0))
        );
        let json = serde_json::to_value(&table).unwrap();
        assert_eq!(json["rows"][0]["cells"][0]["uncalculated"], true);
        assert!(json["rows"][0]["cells"][4].get("uncalculated").is_none());
    }

    #[test]
    fn test_parse_sheet_trims_trailing_rows_with_explicit_empty_cells() {
        // Reproduces issue #6: rows with explicit empty cell references (e.g. from
        // conditional formatting) must be trimmed from the trailing end.
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>data</t></is></c>
                    </row>
                    <row r="2">
                        <c r="A2"/>
                        <c r="B2"/>
                    </row>
                    <row r="3">
                        <c r="A3"/>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(
            table.rows.len(),
            1,
            "trailing empty-cell rows must be trimmed"
        );
        assert_eq!(table.rows[0].cells[0].plain_text(), "data");
    }

    #[test]
    fn test_parse_sheet_preserves_formula_only_sparse_middle_cell_position() {
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>left</t></is></c>
                        <c r="C1"><f>SUM(A1:B1)</f></c>
                        <c r="E1" t="inlineStr"><is><t>right</t></is></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(table.rows.len(), 1);
        assert_eq!(table.rows[0].cells.len(), 5);
        assert_eq!(table.rows[0].cells[0].plain_text(), "left");
        assert_eq!(table.rows[0].cells[1].plain_text(), "");
        assert_eq!(table.rows[0].cells[2].plain_text(), "");
        assert_eq!(table.rows[0].cells[3].plain_text(), "");
        assert_eq!(table.rows[0].cells[4].plain_text(), "right");
    }

    #[test]
    fn test_parse_sheet_preserves_explicit_empty_cell_position() {
        // An explicit empty cell in a MIDDLE position (not trailing) must be preserved.
        // Trailing empty columns are trimmed by the post-parse column-trim pass, but
        // interior gaps between content cells must remain to keep column alignment.
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>value</t></is></c>
                        <c r="C1"/>
                        <c r="E1" t="inlineStr"><is><t>end</t></is></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(table.rows.len(), 1);
        // E1 (index 4) is the rightmost content cell → keep = 5
        // Interior gaps B1 and C1/D1 are preserved.
        assert_eq!(table.rows[0].cells.len(), 5);
        assert_eq!(table.rows[0].cells[0].plain_text(), "value");
        assert_eq!(table.rows[0].cells[1].plain_text(), "");
        assert_eq!(table.rows[0].cells[2].plain_text(), "");
        assert_eq!(table.rows[0].cells[3].plain_text(), "");
        assert_eq!(table.rows[0].cells[4].plain_text(), "end");
    }

    #[test]
    fn test_parse_sheet_trims_trailing_empty_columns() {
        // Columns C, D (gap), E contain only empty cells — they should be trimmed.
        // Data is only in columns A and B.
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>H1</t></is></c>
                        <c r="B1" t="inlineStr"><is><t>H2</t></is></c>
                        <c r="D1"/>
                        <c r="E1"/>
                    </row>
                    <row r="2">
                        <c r="A2" t="inlineStr"><is><t>val</t></is></c>
                        <c r="B2" t="inlineStr"><is><t>42</t></is></c>
                        <c r="D2"/>
                        <c r="E2"/>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(table.rows.len(), 2);
        // Rightmost non-empty column is B (index 1), so each row should have 2 cells.
        // Note: push_cell_with_row_local_spacing adds gap cell for C before D,
        // so before trim each row has [A, B, gap-C, D, E] = 5 cells.
        assert_eq!(
            table.rows[0].cells.len(),
            2,
            "trailing empty columns (C gap, D, E) must be trimmed; got {} cells",
            table.rows[0].cells.len()
        );
        assert_eq!(table.rows[0].cells[0].plain_text(), "H1");
        assert_eq!(table.rows[0].cells[1].plain_text(), "H2");
        assert_eq!(table.rows[1].cells.len(), 2);
    }

    #[test]
    fn test_parse_sheet_preserves_middle_empty_row() {
        // Empty rows between data rows must NOT be trimmed — only trailing ones.
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="inlineStr"><is><t>first</t></is></c>
                    </row>
                    <row r="2">
                        <c r="A2"/>
                    </row>
                    <row r="3">
                        <c r="A3" t="inlineStr"><is><t>third</t></is></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(
            table.rows.len(),
            3,
            "middle empty row must be preserved, only trailing empty rows are trimmed"
        );
        assert_eq!(table.rows[0].cells[0].plain_text(), "first");
        assert_eq!(table.rows[2].cells[0].plain_text(), "third");
    }

    /// The fuzzer's worksheet, cut down: a cell whose `r` is a long run of letters. It
    /// panicked with overflow checks; it is a cell in the next column.
    #[test]
    fn a_cell_whose_reference_is_not_a_cell_takes_the_next_column() {
        let parser = test_parser();
        let sheet_xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <sheetData><row r="1">
                <c r="A1" t="inlineStr"><is><t>a</t></is></c>
                <c r="application/vnd.openxmlformats-officedocument.wordprocessingml.dB2"><v>1</v></c>
                <c r="ZZZZZZ1"><v>2</v></c>
            </row></sheetData></worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        let texts: Vec<String> = table.rows[0].cells.iter().map(|c| c.plain_text()).collect();
        assert_eq!(texts, ["a", "1", "2"]);
    }

    #[test]
    fn test_parse_sheet_sparse_high_column_reconstruction_is_row_local() {
        let parser = test_parser();
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="BA1" t="inlineStr"><is><t>far</t></is></c>
                    </row>
                    <row r="2">
                        <c r="A2" t="inlineStr"><is><t>near</t></is></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let table = parser
            .parse_sheet(
                sheet_xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap();

        assert_eq!(table.rows.len(), 2);
        assert_eq!(table.rows[0].cells.len(), 53);
        assert_eq!(table.rows[0].cells[52].plain_text(), "far");
        assert_eq!(table.rows[1].cells.len(), 1);
        assert_eq!(table.rows[1].cells[0].plain_text(), "near");
    }

    #[test]
    fn test_parse_cell_ref() {
        // Test cell reference parsing
        assert_eq!(XlsxParser::parse_cell_ref("A1"), Some((0, 1)));
        assert_eq!(XlsxParser::parse_cell_ref("B2"), Some((1, 2)));
        assert_eq!(XlsxParser::parse_cell_ref("Z1"), Some((25, 1)));
        assert_eq!(XlsxParser::parse_cell_ref("AA1"), Some((26, 1)));
        assert_eq!(XlsxParser::parse_cell_ref("AB1"), Some((27, 1)));
        assert_eq!(XlsxParser::parse_cell_ref("AZ1"), Some((51, 1)));
        assert_eq!(XlsxParser::parse_cell_ref("BA1"), Some((52, 1)));
        assert_eq!(XlsxParser::parse_cell_ref("ab3"), Some((27, 3)));
        assert_eq!(
            XlsxParser::parse_cell_ref("XFD1048576"),
            Some((16_383, 1_048_576))
        );
    }

    /// A reference outside the A1 form or past the sheet is no position. The first is a
    /// fuzzer's: its letters overflowed the column (a panic with overflow checks, a wrapped
    /// column of billions without them).
    #[test]
    fn a_reference_that_is_not_a_cell_is_no_position() {
        for reference in [
            "application/vnd.openxmlformats-officedocument.wordprocessingml.dB2",
            "XFE1",
            "ZZZZ1",
            "A0",
            "A1048577",
            "A99999999999",
            "1A",
            "A1B",
            "A",
            "1",
            "",
            "$A$1",
        ] {
            assert_eq!(XlsxParser::parse_cell_ref(reference), None, "{reference}");
        }
    }

    #[test]
    fn test_rels_path_for() {
        assert_eq!(
            XlsxParser::rels_path_for("xl/worksheets/sheet1.xml"),
            "xl/worksheets/_rels/sheet1.xml.rels"
        );
        assert_eq!(
            XlsxParser::rels_path_for("xl/drawings/drawing1.xml"),
            "xl/drawings/_rels/drawing1.xml.rels"
        );
    }

    #[test]
    fn test_resolve_relative_path() {
        assert_eq!(
            XlsxParser::resolve_relative_path("xl/worksheets", "../drawings/drawing1.xml"),
            "xl/drawings/drawing1.xml"
        );
        assert_eq!(
            XlsxParser::resolve_relative_path("xl/drawings", "../media/image1.png"),
            "xl/media/image1.png"
        );
        assert_eq!(
            XlsxParser::resolve_relative_path("", "xl/media/image1.png"),
            "xl/media/image1.png"
        );
    }

    /// Shared-string cells resolve to their text, the sheet is listed by name before
    /// parsing, and only the first row of the sheet is marked as the header.
    #[test]
    fn test_shared_strings_sheet_names_and_header_row() {
        let workbook_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
        let shared_strings = r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
  <si><t>First Name</t></si><si><t>Last Name</t></si><si><t>Ada</t></si><si><t>Lovelace</t></si>
</sst>"#;
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
    <row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>
  </sheetData>
</worksheet>"#;
        let data = create_minimal_xlsx_with_parts(
            Some(workbook_rels),
            None,
            Some(shared_strings),
            sheet_xml,
        );

        let mut parser = XlsxParser::from_bytes(data).unwrap();
        assert_eq!(parser.sheet_names(), ["Sheet1"]);

        let doc = parser.parse().unwrap();
        let table = doc.sections[0]
            .content
            .iter()
            .find_map(|block| match block {
                Block::Table(table) => Some(table),
                _ => None,
            })
            .expect("the sheet becomes a table");
        let texts: Vec<Vec<String>> = table
            .rows
            .iter()
            .map(|row| row.cells.iter().map(|cell| cell.plain_text()).collect())
            .collect();
        assert_eq!(texts, [["First Name", "Last Name"], ["Ada", "Lovelace"]]);
        assert!(table.rows[0].is_header);
        assert!(!table.rows[1].is_header);
    }

    fn create_minimal_xlsx(
        workbook_rels_xml: Option<&str>,
        sheet_rels_xml: Option<&str>,
    ) -> Vec<u8> {
        create_minimal_xlsx_with_parts(
            workbook_rels_xml,
            sheet_rels_xml,
            None,
            r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Hello</t></is></c>
    </row>
  </sheetData>
</worksheet>"#,
        )
    }

    fn create_minimal_xlsx_with_parts(
        workbook_rels_xml: Option<&str>,
        sheet_rels_xml: Option<&str>,
        shared_strings_xml: Option<&str>,
        sheet_xml: &str,
    ) -> Vec<u8> {
        use std::io::{Cursor, Write};

        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>"#,
        )
        .unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .unwrap();

        if let Some(workbook_rels_xml) = workbook_rels_xml {
            zip.start_file("xl/_rels/workbook.xml.rels", options)
                .unwrap();
            zip.write_all(workbook_rels_xml.as_bytes()).unwrap();
        }

        zip.start_file("xl/workbook.xml", options).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"#,
        )
        .unwrap();

        if let Some(sheet_rels_xml) = sheet_rels_xml {
            zip.start_file("xl/worksheets/_rels/sheet1.xml.rels", options)
                .unwrap();
            zip.write_all(sheet_rels_xml.as_bytes()).unwrap();
        }

        if let Some(shared_strings_xml) = shared_strings_xml {
            zip.start_file("xl/sharedStrings.xml", options).unwrap();
            zip.write_all(shared_strings_xml.as_bytes()).unwrap();
        }

        zip.start_file("xl/worksheets/sheet1.xml", options).unwrap();
        zip.write_all(sheet_xml.as_bytes()).unwrap();

        zip.finish().unwrap().into_inner()
    }

    #[test]
    fn test_parse_relationships() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/>
            </Relationships>"#;

        let rels = XlsxParser::parse_relationships(xml);
        assert_eq!(rels.len(), 2);

        let (rel_type, target) = rels.get("rId1").unwrap();
        assert!(rel_type.contains("drawing"));
        assert_eq!(target, "../drawings/drawing1.xml");

        let (rel_type, _) = rels.get("rId2").unwrap();
        assert!(rel_type.contains("printerSettings"));
    }

    #[test]
    fn test_cell_carriage_returns_do_not_break_markdown_table() {
        // Excel/openpyxl store in-cell CR and CRLF as &#13; character
        // references. A bare CR leaking into a Markdown pipe table splits
        // the row across physical lines (issue #7).
        let workbook_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>h1</t></is></c>
      <c r="B1" t="inlineStr"><is><t>h2</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>cr</t></is></c>
      <c r="B2" t="inlineStr"><is><t>line one&#13;line two</t></is></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>crlf</t></is></c>
      <c r="B3" t="inlineStr"><is><t>line one&#13;&#10;line two</t></is></c>
    </row>
  </sheetData>
</worksheet>"#;
        let data = create_minimal_xlsx_with_parts(Some(workbook_rels), None, None, sheet_xml);

        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();
        let md =
            crate::render::to_markdown(&doc, &crate::render::RenderOptions::default()).unwrap();

        assert!(!md.contains('\r'), "bare CR leaked into markdown: {md:?}");
        for label in ["cr", "crlf"] {
            let row_line = md
                .lines()
                .find(|l| l.starts_with(&format!("| {label} ")))
                .unwrap_or_else(|| panic!("row '{label}' missing in:\n{md}"));
            assert!(
                row_line.contains("line one") && row_line.contains("line two"),
                "row '{label}' split across lines:\n{md}"
            );
        }
    }

    /// A worksheet around `body` (its `<sheetData>`/`<mergeCells>` children).
    fn worksheet(body: &str) -> String {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{body}</worksheet>"#
        )
    }

    fn sheet_table(body: &str) -> Table {
        let xml = worksheet(body);
        test_parser()
            .parse_sheet(
                &xml,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                Vec::new(),
            )
            .unwrap()
    }

    use crate::model::RowVisibility;

    fn row_states(table: &Table) -> Vec<(u32, RowVisibility)> {
        let rows = table.rows.iter();
        rows.map(|r| (r.sheet_row.unwrap(), r.visibility)).collect()
    }

    /// The view of another user, kept in the sheet, is not the one it opens in.
    #[test]
    fn a_zero_in_a_sheet_that_shows_none_is_marked_as_not_shown() {
        let cells = r#"<sheetData><row r="1"><c r="A1"><v>0</v></c><c r="B1"><v>7</v></c></row></sheetData>"#;
        for (view, shown) in [
            (
                r#"<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews>"#,
                Some(""),
            ),
            (
                r#"<sheetViews><sheetView workbookViewId="0"/><sheetView showZeros="0" workbookViewId="1"/></sheetViews>"#,
                None,
            ),
            ("", None),
        ] {
            let table = sheet_table(&format!("{view}{cells}"));
            let cells = &table.rows[0].cells;
            assert_eq!(cells[0].plain_text(), "0");
            assert_eq!(cells[0].displayed.as_deref(), shown, "{view}");
            assert_eq!(cells[1].displayed, None);
        }
    }

    #[test]
    fn hidden_rows_and_columns_are_marked_and_kept() {
        let table = sheet_table(
            r#"<cols><col min="2" max="2" hidden="1"/><col min="3" max="3" hidden="0"/>
               <col min="4" max="16384" hidden="true"/></cols>
               <sheetData><row r="4"><c r="A4"><v>1</v></c><c r="C4"><v>2</v></c></row>
               <row r="7" hidden="1"><c r="B7"><v>3</v></c></row>
               <row r="8" collapsed="1"><c r="A8"><v>4</v></c></row></sheetData>"#,
        );
        use RowVisibility::{Hidden, Visible};
        assert_eq!(
            row_states(&table),
            [(4, Visible), (7, Hidden), (8, Visible)]
        );
        assert_eq!(table.rows[1].cells[1].plain_text(), "3");
        // Columns past the table's last are none of its.
        assert_eq!(table.hidden_columns, [2]);
        let json = serde_json::to_value(&table).unwrap();
        assert_eq!(json["rows"][1]["visibility"], "hidden");
        assert!(json["rows"][0].get("visibility").is_none());
        assert_eq!(json["hidden_columns"], serde_json::json!([2]));
    }

    #[test]
    fn a_filter_in_force_tells_its_rows_from_hidden_ones() {
        let rows = r#"<sheetData><row r="1" hidden="1"><c r="A1"><v>1</v></c></row>
            <row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>
            <row r="4" hidden="1"><c r="A4"><v>4</v></c></row></sheetData>"#;
        let states = |filter: &str| {
            let table = sheet_table(&format!("{rows}{filter}"));
            row_states(&table)
                .into_iter()
                .map(|r| r.1)
                .collect::<Vec<_>>()
        };
        use RowVisibility::{Filtered, Hidden, Visible};
        // The header row of the range is not filtered, nor is a row below it.
        assert_eq!(
            states(
                r#"<autoFilter ref="A1:B3"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter>"#
            ),
            [Hidden, Filtered, Visible, Hidden]
        );
        // The buttons alone filter nothing, nor does a filter of a view kept by another user.
        for idle in [
            r#"<autoFilter ref="A1:B3"/>"#,
            r#"<autoFilter ref="A1:B3"><filterColumn colId="0" hiddenButton="1"/></autoFilter>"#,
            r#"<customSheetViews><customSheetView guid="{0}"><autoFilter ref="A1:B3"><filterColumn colId="0"><top10 val="1"/></filterColumn></autoFilter></customSheetView></customSheetViews>"#,
        ] {
            assert_eq!(states(idle), [Hidden, Hidden, Visible, Hidden], "{idle}");
        }
    }

    #[test]
    fn a_table_s_filter_is_read_from_its_own_part() {
        let sheet = worksheet(
            r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row>
               <row r="2" hidden="1"><c r="A2"><v>2</v></c></row></sheetData>"#,
        );
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>"#;
        let part = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" ref="A1:A2"><autoFilter ref="A1:A2"><filterColumn colId="0"><customFilters><customFilter operator="lessThan" val="2"/></customFilters></filterColumn></autoFilter></table>"#;
        let mut data = std::io::Cursor::new(create_minimal_xlsx_with_parts(
            Some(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            Some(rels),
            None,
            &sheet,
        ));
        let mut zip = zip::ZipWriter::new_append(&mut data).unwrap();
        zip.start_file(
            "xl/tables/table1.xml",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        zip.write_all(part.as_bytes()).unwrap();
        zip.finish().unwrap();
        let data = data.into_inner();
        let doc = XlsxParser::from_bytes(data).unwrap().parse().unwrap();
        let Some(Block::Table(table)) = doc.sections[0].content.first() else {
            panic!("no table")
        };
        assert_eq!(table.rows[1].visibility, RowVisibility::Filtered);
    }

    fn row_texts(table: &Table) -> Vec<Vec<String>> {
        table
            .rows
            .iter()
            .map(|r| r.cells.iter().map(|c| c.plain_text()).collect())
            .collect()
    }

    /// The column count of every pipe-table line in `md`.
    fn markdown_table_widths(md: &str) -> Vec<usize> {
        md.lines()
            .filter(|l| l.starts_with('|'))
            .map(|l| l.matches('|').count() - 1)
            .collect()
    }

    fn sheet_markdown(body: &str) -> String {
        let sheet_xml = worksheet(body);
        let workbook_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
        let data = create_minimal_xlsx_with_parts(Some(workbook_rels), None, None, &sheet_xml);
        let doc = XlsxParser::from_bytes(data).unwrap().parse().unwrap();
        crate::render::to_markdown(&doc, &crate::render::RenderOptions::default()).unwrap()
    }

    /// A vertical merge whose covered position the worksheet writes as a cell of its own
    /// (Excel does when the range is styled). The model must record the merge once — on
    /// its owner — or the renderer pads the covered column a second time and every value
    /// to its right shifts out from under its heading.
    const VERTICAL_MERGE_SHEET: &str = r#"
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Group</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Item</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Step</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>A</t></is></c>
      <c r="B2" t="inlineStr"><is><t>x</t></is></c>
      <c r="C2" t="inlineStr"><is><t>1. install</t></is></c>
    </row>
    <row r="3">
      <c r="A3" s="1"/>
      <c r="B3" t="inlineStr"><is><t>y</t></is></c>
      <c r="C3" t="inlineStr"><is><t>2. upgrade</t></is></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>B</t></is></c>
      <c r="B4" t="inlineStr"><is><t>z</t></is></c>
      <c r="C4" t="inlineStr"><is><t>3. verify</t></is></c>
    </row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells>"#;

    #[test]
    fn test_vertical_merge_covered_cell_is_not_a_cell() {
        let table = sheet_table(VERTICAL_MERGE_SHEET);
        assert_eq!(
            row_texts(&table),
            vec![
                vec!["Group", "Item", "Step"],
                vec!["A", "x", "1. install"],
                vec!["y", "2. upgrade"],
                vec!["B", "z", "3. verify"],
            ]
        );
        assert_eq!(table.rows[1].cells[0].row_span, 2);
        assert_eq!(table.cell_columns()[2], vec![1, 2]);
    }

    #[test]
    fn test_vertical_merge_renders_one_column_per_grid_column() {
        let md = sheet_markdown(VERTICAL_MERGE_SHEET);
        let widths = markdown_table_widths(&md);
        assert!(!widths.is_empty(), "no table in:\n{md}");
        assert!(widths.iter().all(|&w| w == 3), "{widths:?} in:\n{md}");
        assert!(
            md.lines()
                .any(|l| l.contains("| y |") && l.trim_end().ends_with("| 2. upgrade |")),
            "the row under the merge must keep its values under their headings:\n{md}"
        );
    }

    #[test]
    fn test_horizontal_merge_covered_cell_is_not_a_cell() {
        let table = sheet_table(
            r#"<sheetData>
                <row r="1">
                    <c r="A1" t="inlineStr"><is><t>Span</t></is></c>
                    <c r="B1" s="1"/>
                    <c r="C1" t="inlineStr"><is><t>C</t></is></c>
                </row>
                <row r="2">
                    <c r="A2" t="inlineStr"><is><t>a</t></is></c>
                    <c r="B2" t="inlineStr"><is><t>b</t></is></c>
                    <c r="C2" t="inlineStr"><is><t>c</t></is></c>
                </row>
            </sheetData>
            <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>"#,
        );
        assert_eq!(
            row_texts(&table),
            vec![vec!["Span", "C"], vec!["a", "b", "c"]]
        );
        assert_eq!(table.rows[0].cells[0].col_span, 2);
        assert_eq!(table.column_count(), 3);
    }

    #[test]
    fn test_unwritten_merge_owner_gets_its_spans() {
        // B2:B3 merged and empty; the worksheet writes neither B2 nor B3.
        let table = sheet_table(
            r#"<sheetData>
                <row r="1">
                    <c r="A1" t="inlineStr"><is><t>a</t></is></c>
                    <c r="B1" t="inlineStr"><is><t>b</t></is></c>
                    <c r="C1" t="inlineStr"><is><t>c</t></is></c>
                </row>
                <row r="2">
                    <c r="A2" t="inlineStr"><is><t>1</t></is></c>
                    <c r="C2" t="inlineStr"><is><t>3</t></is></c>
                </row>
                <row r="3">
                    <c r="A3" t="inlineStr"><is><t>4</t></is></c>
                    <c r="C3" t="inlineStr"><is><t>6</t></is></c>
                </row>
            </sheetData>
            <mergeCells count="1"><mergeCell ref="B2:B3"/></mergeCells>"#,
        );
        assert_eq!(
            row_texts(&table),
            vec![vec!["a", "b", "c"], vec!["1", "", "3"], vec!["4", "6"]]
        );
        assert_eq!(table.rows[1].cells[1].row_span, 2);
        assert_eq!(table.cell_columns()[2], vec![0, 2]);
    }

    #[test]
    fn test_merge_over_an_omitted_row_spans_only_present_rows() {
        // A2:A4 merged, but the worksheet omits row 3 entirely: the table has two rows
        // under the merge's top, not three.
        let table = sheet_table(
            r#"<sheetData>
                <row r="2">
                    <c r="A2" t="inlineStr"><is><t>G</t></is></c>
                    <c r="B2" t="inlineStr"><is><t>x</t></is></c>
                </row>
                <row r="4">
                    <c r="B4" t="inlineStr"><is><t>z</t></is></c>
                </row>
                <row r="5">
                    <c r="A5" t="inlineStr"><is><t>H</t></is></c>
                    <c r="B5" t="inlineStr"><is><t>w</t></is></c>
                </row>
            </sheetData>
            <mergeCells count="1"><mergeCell ref="A2:A4"/></mergeCells>"#,
        );
        assert_eq!(table.rows[0].cells[0].row_span, 2);
        assert_eq!(
            table.cell_columns(),
            vec![vec![0, 1], vec![1], vec![0, 1]],
            "row 5 must start in column 0 — the merge does not reach it"
        );
    }

    #[test]
    fn test_trailing_column_trim_measures_grid_columns() {
        // Row 2 sits under a vertical merge, so its cells start one column right; its
        // last content reaches column C. Trimming by index in the row would cut it.
        let table = sheet_table(
            r#"<sheetData>
                <row r="1">
                    <c r="A1" t="inlineStr"><is><t>G</t></is></c>
                    <c r="B1" t="inlineStr"><is><t>b</t></is></c>
                    <c r="C1" s="1"/>
                    <c r="D1" s="1"/>
                </row>
                <row r="2">
                    <c r="B2" t="inlineStr"><is><t>y</t></is></c>
                    <c r="C2" t="inlineStr"><is><t>z</t></is></c>
                    <c r="D2" s="1"/>
                </row>
            </sheetData>
            <mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells>"#,
        );
        // Row 1's styled empty `C1` is not placed (no content past it); the grid still spans
        // column C because row 2 reaches it.
        assert_eq!(row_texts(&table), vec![vec!["G", "b"], vec!["y", "z"]]);
        assert_eq!(table.column_count(), 3);
    }

    /// A drawing's picture with an SVG original: the PNG is the primary and carries the
    /// picture's description, the SVG is its alternate.
    #[test]
    fn test_drawing_picture_companions_are_marked() {
        let drawing = r#"<?xml version="1.0" encoding="UTF-8"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr>
<xdr:blipFill><a:blip r:embed="rId1"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/></a:ext></a:extLst></a:blip></xdr:blipFill></xdr:pic></xdr:oneCellAnchor>
</xdr:wsDr>"#;
        let rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.svg"/>
</Relationships>"#;
        let mut parser = test_parser();
        parser.container = OoxmlContainer::from_bytes(create_test_zip(&[
            ("xl/drawings/drawing1.xml", drawing),
            ("xl/drawings/_rels/drawing1.xml.rels", rels),
            ("xl/media/image1.png", "png"),
            ("xl/media/image2.svg", "<svg/>"),
        ]))
        .unwrap();
        let mut doc = Document::new();
        parser.extract_resources(&mut doc).unwrap();

        let png = &doc.resources["image1.png"];
        assert_eq!(png.role, ResourceRole::Primary);
        assert_eq!(png.alt_text.as_deref(), Some("Logo"));
        let svg = &doc.resources["image2.svg"];
        assert_eq!(svg.role, ResourceRole::Alternate);
        assert_eq!(svg.companion_of.as_deref(), Some("image1.png"));
    }

    /// Build an XLSX containing one "Place in Cell" rich-value image in B1.
    /// Mirrors the part layout Excel writes: cell `t="e" vm="1"` with a
    /// `#VALUE!` placeholder, resolved through xl/metadata.xml and the
    /// xl/richData/* chain to xl/media/image1.png.
    fn create_rich_value_image_xlsx() -> Vec<u8> {
        create_test_zip(&[
            (
                "[Content_Types].xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
            ),
            (
                "_rels/.rels",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
            ),
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
  <Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue" Target="richData/rdrichvalue.xml"/>
  <Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure" Target="richData/rdrichvaluestructure.xml"/>
  <Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2022/10/relationships/richValueRel" Target="richData/richValueRel.xml"/>
</Relationships>"#,
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>label</t></is></c>
      <c r="B1" t="e" vm="1"><v>#VALUE!</v></c>
    </row>
  </sheetData>
</worksheet>"#,
            ),
            (
                "xl/metadata.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
  <metadataTypes count="1">
    <metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>
  </metadataTypes>
  <futureMetadata name="XLRICHVALUE" count="1">
    <bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk>
  </futureMetadata>
  <valueMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </valueMetadata>
</metadata>"#,
            ),
            (
                "xl/richData/rdrichvaluestructure.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1">
  <s t="_localImage">
    <k n="_rvRel:LocalImageIdentifier" t="i"/>
    <k n="CalcOrigin" t="i"/>
  </s>
</rvStructures>"#,
            ),
            (
                "xl/richData/rdrichvalue.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1">
  <rv s="0"><v>0</v><v>5</v></rv>
</rvData>"#,
            ),
            (
                "xl/richData/richValueRel.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel"
               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <rel r:id="rId1"/>
</richValueRels>"#,
            ),
            (
                "xl/richData/_rels/richValueRel.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>"#,
            ),
            ("xl/media/image1.png", "fake-png-bytes"),
        ])
    }

    #[test]
    fn test_rich_value_in_cell_image_extracted() {
        let data = create_rich_value_image_xlsx();
        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let table = doc.sections[0]
            .content
            .iter()
            .find_map(|b| match b {
                Block::Table(t) => Some(t),
                _ => None,
            })
            .expect("table missing");
        let cell = &table.rows[0].cells[1];

        assert!(
            !cell.plain_text().contains("#VALUE!"),
            "placeholder error text must be replaced by the image: {:?}",
            cell.plain_text()
        );
        let images: Vec<_> = cell.content.iter().flat_map(|p| &p.images).collect();
        assert_eq!(images.len(), 1, "in-cell image not extracted");
        assert_eq!(images[0].resource_id, "image1.png");

        let md =
            crate::render::to_markdown(&doc, &crate::render::RenderOptions::default()).unwrap();
        assert!(
            md.contains("![") && md.contains("image1.png"),
            "markdown must reference the in-cell image:\n{md}"
        );
        assert!(
            doc.resources.contains_key("image1.png"),
            "media file must be extracted as a resource"
        );
    }

    #[test]
    fn test_rich_value_vm_without_rich_data_parts_keeps_placeholder() {
        // A vm attribute with no resolvable richData chain (foreign producer,
        // stripped file) must degrade gracefully: keep the cell text, no panic.
        let workbook_rels = r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="e" vm="1"><v>#VALUE!</v></c>
    </row>
  </sheetData>
</worksheet>"#;
        let data = create_minimal_xlsx_with_parts(Some(workbook_rels), None, None, sheet_xml);

        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        let table = doc.sections[0]
            .content
            .iter()
            .find_map(|b| match b {
                Block::Table(t) => Some(t),
                _ => None,
            })
            .expect("table missing");
        assert!(table.rows[0].cells[0].plain_text().contains("#VALUE!"));
    }

    #[test]
    fn test_xlsx_requires_workbook_relationships() {
        let data = create_minimal_xlsx(None, None);
        let err = XlsxParser::from_bytes(data)
            .err()
            .expect("missing workbook relationships should fail");

        match err {
            Error::MissingComponent(path) => assert_eq!(path, "xl/_rels/workbook.xml.rels"),
            other => panic!("expected missing workbook rels error, got {other:?}"),
        }
    }

    #[test]
    fn test_xlsx_rejects_malformed_workbook_relationships() {
        let data = create_minimal_xlsx(Some("<Relationships"), None);
        let err = XlsxParser::from_bytes(data)
            .err()
            .expect("malformed workbook relationships should fail");

        match err {
            Error::XmlParseWithContext { location, .. } => {
                assert_eq!(location, "xl/_rels/workbook.xml.rels")
            }
            other => panic!("expected malformed workbook rels error, got {other:?}"),
        }
    }

    #[test]
    fn test_xlsx_non_utf8_workbook_is_error() {
        use std::io::{Cursor, Write};
        use zip::write::SimpleFileOptions;

        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>"#).unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#).unwrap();

        zip.start_file("xl/_rels/workbook.xml.rels", options)
            .unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#,
        )
        .unwrap();

        zip.start_file("xl/workbook.xml", options).unwrap();
        zip.write_all(b"<?xml version=\"1.0\"?><workbook>Caf\xe9</workbook>")
            .unwrap();

        let data = zip.finish().unwrap().into_inner();
        let err = match XlsxParser::from_bytes(data) {
            Ok(_) => panic!("non-UTF-8 workbook must surface Error::Encoding"),
            Err(err) => err,
        };

        assert!(
            matches!(err, Error::Encoding(_)),
            "expected Error::Encoding, got {err:?}"
        );
    }

    fn create_minimal_xlsx_with_malformed_optional_part(extra_part_path: &str) -> Vec<u8> {
        use std::io::{Cursor, Write};
        use zip::write::SimpleFileOptions;

        let buf = Cursor::new(Vec::new());
        let mut zip = zip::ZipWriter::new(buf);
        let options =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);

        zip.start_file("[Content_Types].xml", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>"#).unwrap();

        zip.start_file("_rels/.rels", options).unwrap();
        zip.write_all(br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#).unwrap();

        zip.start_file("xl/_rels/workbook.xml.rels", options)
            .unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>"#,
        )
        .unwrap();

        zip.start_file("xl/workbook.xml", options).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheets/>
</workbook>"#,
        )
        .unwrap();

        zip.start_file(extra_part_path, options).unwrap();
        zip.write_all(b"<?xml version=\"1.0\"?><root>Caf\xe9</root>")
            .unwrap();

        zip.finish().unwrap().into_inner()
    }

    #[test]
    fn test_xlsx_non_utf8_optional_parts_surface_encoding_error() {
        // Optional XLSX parts (shared strings, styles) with malformed byte
        // content must surface Error::Encoding instead of being silently
        // treated as absent.
        for part_path in &["xl/sharedStrings.xml", "xl/styles.xml"] {
            let data = create_minimal_xlsx_with_malformed_optional_part(part_path);
            let err = match XlsxParser::from_bytes(data) {
                Ok(_) => panic!("malformed {part_path} must surface Error::Encoding"),
                Err(err) => err,
            };
            assert!(
                matches!(err, Error::Encoding(_)),
                "expected Error::Encoding for {part_path}, got {err:?}"
            );
        }
    }

    #[test]
    fn test_xlsx_allows_missing_optional_sheet_relationships() {
        let data = create_minimal_xlsx(
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"></Relationship>
</Relationships>"#,
            ),
            None,
        );
        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let doc = parser.parse().unwrap();

        assert_eq!(doc.sections.len(), 1);
    }

    #[test]
    fn test_xlsx_rejects_malformed_optional_sheet_relationships() {
        let data = create_minimal_xlsx(
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
            ),
            Some("<Relationships"),
        );
        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let err = parser
            .parse()
            .expect_err("malformed optional sheet relationships should fail");

        match err {
            Error::XmlParseWithContext { location, .. } => {
                assert_eq!(location, "xl/worksheets/_rels/sheet1.xml.rels")
            }
            other => panic!("expected malformed optional sheet rels error, got {other:?}"),
        }
    }

    #[test]
    fn test_xlsx_out_of_range_shared_string_index_is_error() {
        let data = create_minimal_xlsx_with_parts(
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
            ),
            None,
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <si><t>Only entry</t></si>
</sst>"#,
            ),
            r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>3</v></c>
    </row>
  </sheetData>
</worksheet>"#,
        );
        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let err = parser
            .parse()
            .expect_err("out-of-range shared string index should fail");

        match err {
            Error::InvalidData(message) => {
                assert!(message.contains("shared string index out of range: 3"))
            }
            other => panic!("expected invalid shared string error, got {other:?}"),
        }
    }

    #[test]
    fn white_space_round_a_number_is_no_part_of_it() {
        let data = create_minimal_xlsx_with_parts(
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
            ),
            None,
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <si><t>Only entry</t></si>
</sst>"#,
            ),
            r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0 </v></c><c r="B1"><v> 2.5
</v></c><c r="C1" t="b"><v>1 </v></c><c r="D1" t="s"/><c r="E1" t="str"><v> a </v></c>
    </row>
  </sheetData>
</worksheet>"#,
        );
        let doc = XlsxParser::from_bytes(data).unwrap().parse().unwrap();
        let crate::model::Block::Table(table) = &doc.sections[0].content[0] else {
            panic!("a table");
        };
        let texts: Vec<String> = table.rows[0].cells.iter().map(|c| c.plain_text()).collect();
        assert_eq!(texts, ["Only entry", "2.5", "TRUE", "", " a "]);
    }

    #[test]
    fn a_shared_string_that_has_no_number_is_an_error() {
        let data = create_minimal_xlsx_with_parts(
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
            ),
            None,
            Some(
                r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <si><t>Only entry</t></si>
</sst>"#,
            ),
            r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>x</v></c>
    </row>
  </sheetData>
</worksheet>"#,
        );
        let mut parser = XlsxParser::from_bytes(data).unwrap();
        let err = parser
            .parse()
            .expect_err("out-of-range shared string index should fail");

        match err {
            Error::InvalidData(message) => {
                assert!(message.contains("shared string index out of range: x"))
            }
            other => panic!("expected invalid shared string error, got {other:?}"),
        }
    }

    #[test]
    fn test_parse_drawing_images() {
        // Synthetic drawing XML with two images
        let drawing_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <xdr:twoCellAnchor>
                    <xdr:pic>
                        <xdr:nvPicPr>
                            <xdr:cNvPr id="2" name="Logo"/>
                            <xdr:cNvPicPr/>
                        </xdr:nvPicPr>
                        <xdr:blipFill>
                            <a:blip r:embed="rId1"/>
                        </xdr:blipFill>
                        <xdr:spPr>
                            <a:xfrm>
                                <a:off x="0" y="0"/>
                                <a:ext cx="914400" cy="457200"/>
                            </a:xfrm>
                        </xdr:spPr>
                    </xdr:pic>
                </xdr:twoCellAnchor>
                <xdr:twoCellAnchor>
                    <xdr:pic>
                        <xdr:nvPicPr>
                            <xdr:cNvPr id="3" name="Chart Screenshot"/>
                            <xdr:cNvPicPr/>
                        </xdr:nvPicPr>
                        <xdr:blipFill>
                            <a:blip r:embed="rId2"/>
                        </xdr:blipFill>
                        <xdr:spPr>
                            <a:xfrm>
                                <a:off x="100" y="100"/>
                                <a:ext cx="1828800" cy="1371600"/>
                            </a:xfrm>
                        </xdr:spPr>
                    </xdr:pic>
                </xdr:twoCellAnchor>
            </xdr:wsDr>"#;

        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "image1.png".to_string());
        rels.insert("rId2".to_string(), "image2.jpeg".to_string());

        let images = XlsxParser::parse_drawing_images(drawing_xml, &rels).unwrap();
        assert_eq!(images.len(), 2);

        match &images[0] {
            Block::Image {
                resource_id,
                alt_text,
                width,
                height,
            } => {
                assert_eq!(resource_id, "image1.png");
                assert_eq!(alt_text.as_deref(), Some("Logo"));
                assert_eq!(*width, Some(914400));
                assert_eq!(*height, Some(457200));
            }
            other => panic!("Expected Block::Image, got {:?}", other),
        }

        match &images[1] {
            Block::Image {
                resource_id,
                alt_text,
                width,
                height,
            } => {
                assert_eq!(resource_id, "image2.jpeg");
                assert_eq!(alt_text.as_deref(), Some("Chart Screenshot"));
                assert_eq!(*width, Some(1828800));
                assert_eq!(*height, Some(1371600));
            }
            other => panic!("Expected Block::Image, got {:?}", other),
        }
    }

    /// A shape filled with a picture (`xdr:sp > xdr:spPr > a:blipFill`) shows that image on
    /// the sheet like a picture does; a shape with a colour fill, or one whose text is all it
    /// has, adds no image.
    #[test]
    fn a_picture_that_is_not_displayed_is_marked_hidden() {
        let picture = |properties: &str| {
            format!(
                r#"<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="P" {properties}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill><xdr:spPr/></xdr:pic></xdr:oneCellAnchor>"#
            )
        };
        let xml = format!(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{}{}</xdr:wsDr>"#,
            picture(r#"hidden="1""#),
            picture("")
        );
        let rels = HashMap::from([("rId1".to_string(), "image1.png".to_string())]);
        let images = XlsxParser::parse_drawing_images(&xml, &rels).unwrap();
        assert!(matches!(&images[0], Block::Paragraph(p) if p.images[0].hidden));
        assert!(matches!(&images[1], Block::Image { .. }));
    }

    #[test]
    fn test_parse_drawing_images_includes_picture_filled_shapes() {
        let drawing_xml = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:sp macro="" textlink="">
      <xdr:nvSpPr><xdr:cNvPr id="2" name="Banner"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500" cy="300"/></a:xfrm><a:blipFill><a:blip r:embed="rId1"/></a:blipFill></xdr:spPr>
      <xdr:txBody><a:p><a:r><a:t>Caption</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:sp macro="" textlink="">
      <xdr:nvSpPr><xdr:cNvPr id="3" name="Plain"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr>
    </xdr:sp>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#;
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "image1.png".to_string());

        let images = XlsxParser::parse_drawing_images(drawing_xml, &rels).unwrap();

        assert_eq!(images.len(), 1, "images: {images:?}");
        match &images[0] {
            Block::Image {
                resource_id,
                alt_text,
                width,
                height,
            } => {
                assert_eq!(resource_id, "image1.png");
                assert_eq!(alt_text.as_deref(), Some("Banner"));
                assert_eq!((*width, *height), (Some(500), Some(300)));
            }
            other => panic!("Expected Block::Image, got {other:?}"),
        }
    }

    /// A worksheet's background picture is `<picture r:id>`; a sheet without one has none.
    #[test]
    fn test_sheet_background_picture_relationship() {
        let with = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><picture r:id="rId3"/></worksheet>"#;
        let without = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#;
        assert_eq!(sheet_picture_rel(with).as_deref(), Some("rId3"));
        assert_eq!(sheet_picture_rel(without), None);
    }

    #[test]
    fn test_parse_drawing_images_empty_blip() {
        // Test with self-closing blip element (empty element form)
        let drawing_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <xdr:oneCellAnchor>
                    <xdr:pic>
                        <xdr:nvPicPr>
                            <xdr:cNvPr id="2" name="Pic1"/>
                            <xdr:cNvPicPr/>
                        </xdr:nvPicPr>
                        <xdr:blipFill>
                            <a:blip r:embed="rId1"></a:blip>
                        </xdr:blipFill>
                        <xdr:spPr/>
                    </xdr:pic>
                </xdr:oneCellAnchor>
            </xdr:wsDr>"#;

        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "image1.png".to_string());

        let images = XlsxParser::parse_drawing_images(drawing_xml, &rels).unwrap();
        assert_eq!(images.len(), 1);

        match &images[0] {
            Block::Image {
                resource_id,
                alt_text,
                ..
            } => {
                assert_eq!(resource_id, "image1.png");
                assert_eq!(alt_text.as_deref(), Some("Pic1"));
            }
            other => panic!("Expected Block::Image, got {:?}", other),
        }
    }

    #[test]
    fn test_parse_drawing_no_images() {
        // Drawing with only shapes (no pic elements) — like existing test files
        let drawing_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <xdr:twoCellAnchor>
                    <xdr:sp macro="" textlink="">
                        <xdr:nvSpPr>
                            <xdr:cNvPr id="5" name="Rectangle 0"/>
                            <xdr:cNvSpPr/>
                        </xdr:nvSpPr>
                        <xdr:spPr>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                        </xdr:spPr>
                    </xdr:sp>
                </xdr:twoCellAnchor>
            </xdr:wsDr>"#;

        let rels = HashMap::new();
        let images = XlsxParser::parse_drawing_images(drawing_xml, &rels).unwrap();
        assert!(images.is_empty());
    }

    #[test]
    fn test_parse_hyperlinks() {
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="s"><v>0</v></c>
                        <c r="B1" t="s"><v>1</v></c>
                    </row>
                </sheetData>
                <hyperlinks>
                    <hyperlink ref="A1" r:id="rId1"/>
                    <hyperlink ref="B1" r:id="rId2" display="Example"/>
                </hyperlinks>
            </worksheet>"#;

        let rels_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/>
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://rust-lang.org" TargetMode="External"/>
                <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
            </Relationships>"#;

        let sheet_rels = XlsxParser::parse_relationships(rels_xml);
        let hyperlinks = XlsxParser::parse_hyperlinks(sheet_xml, &sheet_rels);

        assert_eq!(hyperlinks.len(), 2);
        assert_eq!(hyperlinks.get("A1").unwrap(), "https://example.com");
        assert_eq!(hyperlinks.get("B1").unwrap(), "https://rust-lang.org");
    }

    #[test]
    fn test_parse_hyperlinks_empty() {
        // Sheet with no hyperlinks section
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <sheetData>
                    <row r="1">
                        <c r="A1" t="s"><v>0</v></c>
                    </row>
                </sheetData>
            </worksheet>"#;

        let sheet_rels = HashMap::new();
        let hyperlinks = XlsxParser::parse_hyperlinks(sheet_xml, &sheet_rels);
        assert!(hyperlinks.is_empty());
    }

    #[test]
    fn test_parse_hyperlinks_non_hyperlink_rels_ignored() {
        // hyperlink element references a non-hyperlink relationship (should be ignored)
        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <sheetData/>
                <hyperlinks>
                    <hyperlink ref="A1" r:id="rId1"/>
                </hyperlinks>
            </worksheet>"#;

        let rels_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
            </Relationships>"#;

        let sheet_rels = XlsxParser::parse_relationships(rels_xml);
        let hyperlinks = XlsxParser::parse_hyperlinks(sheet_xml, &sheet_rels);
        assert!(hyperlinks.is_empty());
    }

    #[test]
    fn test_parse_comments_xml_basic() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <authors>
                    <author>John Doe</author>
                </authors>
                <commentList>
                    <comment ref="A1" authorId="0">
                        <text>
                            <r><t>This is a comment</t></r>
                        </text>
                    </comment>
                    <comment ref="B5" authorId="0">
                        <text>
                            <r><t>Another comment</t></r>
                        </text>
                    </comment>
                </commentList>
            </comments>"#;

        let comments = XlsxParser::parse_comments_xml(xml);
        assert_eq!(comments.len(), 2);
        assert_eq!(comments.get("A1").unwrap(), "This is a comment");
        assert_eq!(comments.get("B5").unwrap(), "Another comment");
    }

    #[test]
    fn test_parse_comments_xml_multiple_runs() {
        // The runs of a comment are one text, as those of a cell are.
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <authors><author>Author</author></authors>
                <commentList>
                    <comment ref="C3" authorId="0">
                        <text>
                            <r><t>First pa</t></r>
                            <r><t>rt:</t></r>
                            <r><t xml:space="preserve"> second part</t></r>
                            <rPh sb="0" eb="1"><t>aloud</t></rPh>
                        </text>
                    </comment>
                </commentList>
            </comments>"#;

        let comments = XlsxParser::parse_comments_xml(xml);
        assert_eq!(comments.len(), 1);
        assert_eq!(comments.get("C3").unwrap(), "First part: second part");
    }

    #[test]
    fn test_parse_comments_xml_empty() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <authors><author>Author</author></authors>
                <commentList/>
            </comments>"#;

        let comments = XlsxParser::parse_comments_xml(xml);
        assert!(comments.is_empty());
    }

    #[test]
    fn test_parse_comments_xml_case_insensitive_ref() {
        // Cell ref should be uppercased
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <authors><author>Author</author></authors>
                <commentList>
                    <comment ref="a1" authorId="0">
                        <text><r><t>Lowercase ref</t></r></text>
                    </comment>
                </commentList>
            </comments>"#;

        let comments = XlsxParser::parse_comments_xml(xml);
        assert_eq!(comments.len(), 1);
        assert!(comments.contains_key("A1"));
        assert_eq!(comments.get("A1").unwrap(), "Lowercase ref");
    }

    #[test]
    fn test_parse_comments_xml_malformed_entity_preserves_raw_text() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                <authors><author>Author</author></authors>
                <commentList>
                    <comment ref="A1" authorId="0">
                        <text><r><t>Bad &bogus; comment</t></r></text>
                    </comment>
                </commentList>
            </comments>"#;

        let comments = XlsxParser::parse_comments_xml(xml);
        assert_eq!(comments.get("A1").unwrap(), "Bad &bogus; comment");
    }

    #[test]
    fn test_find_and_parse_comments_resolves_path() {
        // Verify find_and_parse_comments looks for "comments" in relationship types
        let rels_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
            </Relationships>"#;

        let sheet_rels = XlsxParser::parse_relationships(rels_xml);

        // Verify the relationship is correctly identified as comments type
        let (rel_type, target) = sheet_rels.get("rId2").unwrap();
        assert!(rel_type.contains("comments"));
        assert_eq!(target, "../comments1.xml");

        // Verify path resolution
        let resolved = XlsxParser::resolve_relative_path("xl/worksheets", target);
        assert_eq!(resolved, "xl/comments1.xml");
    }

    #[test]
    fn test_xlsx_inline_str_mixed_entities_preserve_legitimate_and_malformed() {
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
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#).unwrap();

            zip.start_file("_rels/.rels", options).unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#).unwrap();

            zip.start_file("xl/_rels/workbook.xml.rels", options)
                .unwrap();
            zip.write_all(br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#).unwrap();

            zip.start_file("xl/workbook.xml", options).unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
            )
            .unwrap();

            zip.start_file("xl/worksheets/sheet1.xml", options).unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="str"><v>A &amp; B &bogus; C</v></c></row>
  </sheetData>
</worksheet>"#,
            )
            .unwrap();

            zip.finish().unwrap();
        }

        let mut parser = XlsxParser::from_bytes(buf).expect("parser opens");
        let doc = parser.parse().expect("document parses");
        let text = doc.plain_text();
        assert!(
            text.contains("A & B &bogus; C"),
            "expected legitimate decoded + malformed preserved; got {text:?}"
        );
        assert!(
            !text.contains("A &amp; B"),
            "legitimate entity must not remain escaped; got {text:?}"
        );
    }

    #[test]
    fn test_xlsx_missing_workbook_surfaces_missing_component() {
        use std::io::Write;

        let mut buf = Vec::new();
        {
            let cursor = std::io::Cursor::new(&mut buf);
            let mut zip = zip::ZipWriter::new(cursor);
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored);

            zip.start_file("[Content_Types].xml", options).unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>"#,
            )
            .unwrap();

            zip.start_file("_rels/.rels", options).unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
            )
            .unwrap();

            // xl/workbook.xml INTENTIONALLY ABSENT.
            // xl/_rels/workbook.xml.rels must be present — otherwise the earlier
            // read_required_relationships_for_part call in from_container would
            // fail first, masking the workbook-missing error we're testing.
            zip.start_file("xl/_rels/workbook.xml.rels", options)
                .unwrap();
            zip.write_all(
                br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
            )
            .unwrap();

            zip.finish().unwrap();
        }

        let err = XlsxParser::from_bytes(buf)
            .err()
            .expect("must fail on missing workbook");
        match err {
            Error::MissingComponent(path) => {
                assert_eq!(path, "xl/workbook.xml");
            }
            other => panic!("expected MissingComponent(\"xl/workbook.xml\"), got {other:?}"),
        }
    }
}
