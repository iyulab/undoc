//! Plain text renderer implementation.

use crate::error::Result;
use crate::model::{Block, Document, Paragraph, Section, Table};
use unicode_width::UnicodeWidthStr;

use super::options::RenderOptions;

/// Convert a Document to plain text.
pub fn to_text(doc: &Document, options: &RenderOptions) -> Result<String> {
    let doc = &*doc.as_rendered(options.include_hidden);
    let mut output = String::new();

    // Render each section
    let shown = doc.sections.iter().filter(|s| s.visibility.is_visible());
    for (i, section) in shown.enumerate() {
        if i > 0 && options.paragraph_spacing {
            output.push_str("\n\n");
        }

        render_section(section, options, &mut output);
    }

    // Apply cleanup if configured
    let result = if let Some(ref cleanup) = options.cleanup {
        super::cleanup::clean_text(&output, cleanup)
    } else {
        output.trim_matches('\n').to_string()
    };

    Ok(result)
}

/// Render a single [`Section`](crate::model::Section) as [`to_text`] does, for writing a document
/// section by section: the texts of its sections one after another are its text, but for the empty
/// lines at either end of it and for the cleanup, which reads the whole.
///
/// `follows` is whether another section was written before it. A hidden sheet or slide gives an
/// empty string, unless `options.include_hidden` is set.
pub fn render_section_to_text(section: &Section, follows: bool, options: &RenderOptions) -> String {
    let section = section.as_rendered(options.include_hidden);
    let mut output = String::new();
    if section.visibility.is_visible() {
        if follows && options.paragraph_spacing {
            output.push_str("\n\n");
        }
        render_section(&section, options, &mut output);
    }
    output
}

fn render_section(section: &Section, options: &RenderOptions, output: &mut String) {
    // Add section name if present
    if let Some(ref name) = section.name {
        output.push_str(name);
        output.push_str("\n\n");
    }

    // Render content blocks
    for block in &section.content {
        match block {
            Block::Paragraph(para) => {
                let text = render_paragraph_text(para, options);
                if !text.is_empty() || options.include_empty_paragraphs {
                    output.push_str(&text);
                    output.push('\n');
                    if options.paragraph_spacing {
                        output.push('\n');
                    }
                }
            }
            Block::Table(table) => {
                if let Some(caption) = table.caption_line() {
                    output.push_str(&caption);
                    output.push('\n');
                }
                output.push_str(&render_table_text(table, options));
                output.push_str("\n\n");
            }
            Block::PageBreak | Block::SectionBreak => {
                output.push_str("\n---\n\n");
            }
            Block::Note { comment, .. } if comment.is_some() && !options.include_comments => {}
            Block::Note {
                label,
                content,
                comment,
            } => {
                let text: Vec<String> = content
                    .iter()
                    .map(|p| render_paragraph_text(p, options))
                    .collect();
                let lead = comment.as_ref().map(|c| c.lead()).unwrap_or_default();
                output.push_str(&format!("[^{label}]: {lead}{}\n", text.join("\n")));
                if options.paragraph_spacing {
                    output.push('\n');
                }
            }
            Block::Image { alt_text, .. } => {
                if let Some(alt) = alt_text {
                    output.push_str(&format!("[Image: {}]\n", alt));
                } else {
                    output.push_str("[Image]\n");
                }
            }
        }
    }

    // Render notes if present (for PPTX)
    if let Some(ref notes) = section.notes {
        if !notes.is_empty() {
            output.push_str("\nNotes:\n");
            for note in notes {
                let text = render_paragraph_text(note, options);
                if !text.is_empty() {
                    output.push_str(&text);
                    output.push('\n');
                }
            }
        }
    }
    if !section.comments.is_empty() && options.include_comments {
        output.push_str("\nComments:\n");
        for comment in &section.comments {
            output.push_str(&comment.line());
            output.push('\n');
        }
    }
}

/// Render a paragraph to plain text.
fn render_paragraph_text(para: &Paragraph, options: &RenderOptions) -> String {
    let mut output = String::new();

    // Handle list items
    if let Some(ref list_info) = para.list_info {
        // The level of a heading's number is the heading's, not a nesting to indent by.
        let depth = if para.heading.is_heading() {
            0
        } else {
            list_info.level as usize
        };
        let indent = "  ".repeat(depth);
        output.push_str(&indent);
        match list_info.list_type {
            crate::model::ListType::Bullet => {
                // A letter standing for a bullet (the `o` of Courier New) would read as text.
                let marker = list_info
                    .marker_text
                    .as_deref()
                    .filter(|text| !text.chars().any(char::is_alphanumeric));
                output.push_str(marker.unwrap_or("•"));
                output.push(' ');
            }
            crate::model::ListType::Numbered => match &list_info.marker_text {
                Some(marker) => output.push_str(&format!("{marker} ")),
                None => output.push_str(&format!("{}. ", list_info.number.unwrap_or(1))),
            },
            crate::model::ListType::None => {}
        }
    }

    // The runs carry their own whitespace (`xml:space="preserve"`), so they are written
    // side by side: a word split across two runs is still one word.
    output.push_str(&para.text_of(|run| options.shows_run(run)));

    output
}

/// Flatten cell text onto one line: any line break (LF, CRLF, or a bare CR
/// that would split the table row) becomes a single space.
fn cell_single_line_text(cell: &crate::model::Cell, options: &RenderOptions) -> String {
    options
        .cell_text(cell)
        .replace("\r\n", "\n")
        .replace(['\n', '\r'], " ")
}

/// Render a table to plain text (ASCII table).
/// Uses unicode-width to correctly align CJK characters (which take 2 columns in terminals).
fn render_table_text(table: &Table, options: &RenderOptions) -> String {
    if table.is_empty() {
        return String::new();
    }

    // Merges are placed on a flat grid first — see `super::grid`. Without it a row of
    // merged group labels is narrower than the table, and padding it at either end moves
    // every value out from under its heading.
    let grid = super::grid::lay_out(table);
    let col_count = grid.first().map_or(0, Vec::len);
    if col_count == 0 {
        return String::new();
    }

    let mut widths: Vec<usize> = vec![0; col_count];
    for slots in &grid {
        for (col, slot) in slots.iter().enumerate() {
            if let Some(cell) = slot {
                // Use display width for correct CJK alignment
                widths[col] = widths[col].max(cell_single_line_text(cell, options).width());
            }
        }
    }

    // Minimum width of 3 for readability
    for w in &mut widths {
        *w = (*w).max(3);
    }

    let mut output = String::new();

    // Top border
    output.push('+');
    for w in &widths {
        output.push_str(&"-".repeat(*w + 2));
        output.push('+');
    }
    output.push('\n');

    // Rows
    for (row_idx, slots) in grid.iter().enumerate() {
        output.push('|');

        for (col, slot) in slots.iter().enumerate() {
            let text = slot
                .map(|cell| cell_single_line_text(cell, options))
                .unwrap_or_default();
            output.push_str(&format!(" {} |", pad_to_width(&text, widths[col])));
        }
        output.push('\n');

        // Separator after header row
        if row_idx == 0 && table.rows[row_idx].is_header {
            output.push('+');
            for w in &widths {
                output.push_str(&"=".repeat(*w + 2));
                output.push('+');
            }
            output.push('\n');
        }
    }

    // Bottom border
    output.push('+');
    for w in &widths {
        output.push_str(&"-".repeat(*w + 2));
        output.push('+');
    }

    output
}

/// Pad a string to reach a target display width.
/// Accounts for CJK characters which take 2 columns in terminals.
fn pad_to_width(s: &str, target_width: usize) -> String {
    let current_width = s.width();
    if current_width >= target_width {
        s.to_string()
    } else {
        let padding = target_width - current_width;
        format!("{}{}", s, " ".repeat(padding))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{Cell, HeadingLevel, Row, Section, TextRun};

    #[test]
    fn test_basic_paragraph() {
        let para = Paragraph::with_text("Hello, World!");
        let text = render_paragraph_text(&para, &RenderOptions::default());
        assert_eq!(text, "Hello, World!");
    }

    #[test]
    fn test_runs_are_written_side_by_side() {
        let mut para = Paragraph::new();
        para.runs.push(TextRun::plain("DRB"));
        para.runs.push(TextRun::plain("D and H"));
        para.runs.push(TextRun::plain("2O"));
        assert_eq!(
            render_paragraph_text(&para, &RenderOptions::default()),
            "DRBD and H2O"
        );
    }

    #[test]
    fn test_table_cell_carriage_returns_do_not_split_rows() {
        // Defense-in-depth mirror of the markdown renderer test: a bare CR
        // in cell text must not break an ASCII table row (issue #7).
        let mut table = Table::new();
        table.add_row(Row {
            cells: vec![Cell::with_text("line one\rline two")],
            is_header: false,
            ..Default::default()
        });

        let text = render_table_text(&table, &RenderOptions::default());
        assert!(!text.contains('\r'), "bare CR leaked into table: {text:?}");
        let row_line = text
            .lines()
            .find(|l| l.contains("line one"))
            .expect("row missing");
        assert!(
            row_line.contains("line two"),
            "row split across lines: {text:?}"
        );
    }

    #[test]
    fn test_document_to_text() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::heading(HeadingLevel::H1, "Test"));
        section.add_paragraph(Paragraph::with_text("Content."));
        doc.add_section(section);

        let options = RenderOptions::default();
        let text = to_text(&doc, &options).unwrap();
        assert!(text.contains("Test"));
        assert!(text.contains("Content."));
    }

    #[test]
    fn test_to_text_preserves_boundary_spaces() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph::with_text("  padded text  "));
        doc.add_section(section);

        let text = to_text(&doc, &RenderOptions::default()).unwrap();
        assert_eq!(text, "  padded text  ");
    }

    #[test]
    fn test_to_text_preserves_run_line_and_page_breaks() {
        let mut doc = Document::new();
        let mut section = Section::new(0);
        section.add_paragraph(Paragraph {
            runs: vec![
                TextRun {
                    text: "Alpha".to_string(),
                    line_break: true,
                    ..Default::default()
                },
                TextRun {
                    text: "Beta".to_string(),
                    page_break: true,
                    ..Default::default()
                },
                TextRun::plain("Gamma"),
            ],
            ..Default::default()
        });
        doc.add_section(section);

        let text = to_text(&doc, &RenderOptions::default()).unwrap();
        assert!(
            text.contains("Alpha\nBeta\n---\nGamma"),
            "unexpected text: {text:?}"
        );
    }

    #[test]
    fn test_table_text() {
        let mut table = Table::new();
        let mut header = Row::header(vec![Cell::header("A"), Cell::header("B")]);
        header.is_header = true;
        table.add_row(header);
        table.add_row(Row {
            cells: vec![Cell::with_text("1"), Cell::with_text("2")],
            is_header: false,
            ..Default::default()
        });

        let text = render_table_text(&table, &RenderOptions::default());
        assert!(text.contains("| A "));
        assert!(text.contains("| B "));
        assert!(text.contains("| 1 "));
        assert!(text.contains("| 2 "));
    }

    #[test]
    fn test_list_items() {
        let mut para = Paragraph::with_text("Item");
        para.list_info = Some(crate::model::ListInfo {
            list_type: crate::model::ListType::Bullet,
            level: 0,
            number: None,
            marker_image: None,
            marker_text: None,
        });

        let text = render_paragraph_text(&para, &RenderOptions::default());
        assert!(text.contains("• Item"));
    }

    #[test]
    fn test_cjk_table_alignment() {
        use unicode_width::UnicodeWidthStr;

        // Test that CJK characters (which take 2 display columns) are properly aligned
        let mut table = Table::new();
        let mut header = Row::header(vec![Cell::header("이름"), Cell::header("값")]);
        header.is_header = true;
        table.add_row(header);
        table.add_row(Row {
            cells: vec![Cell::with_text("홍길동"), Cell::with_text("100")],
            is_header: false,
            ..Default::default()
        });
        table.add_row(Row {
            cells: vec![Cell::with_text("Kim"), Cell::with_text("200")],
            is_header: false,
            ..Default::default()
        });

        let text = render_table_text(&table, &RenderOptions::default());
        let lines: Vec<&str> = text.lines().collect();

        // Get border display width from first line (uses ASCII only, so bytes == display width)
        let border_width = lines[0].width();

        // All lines should have the same DISPLAY width for proper alignment
        // (byte length will differ due to UTF-8 encoding)
        for (i, line) in lines.iter().enumerate() {
            assert_eq!(
                line.width(),
                border_width,
                "Line {} has different display width: '{}' (expected {})",
                i,
                line,
                border_width
            );
        }

        // Verify the table looks correct
        assert!(text.contains("| 이름"));
        assert!(text.contains("| 홍길동"));
        assert!(text.contains("| Kim"));
    }

    #[test]
    fn test_pad_to_width() {
        // ASCII characters: 1 char = 1 width
        assert_eq!(pad_to_width("abc", 5), "abc  ");

        // CJK characters: 1 char = 2 width
        // "한글" has 2 chars but 4 display width
        assert_eq!(pad_to_width("한글", 6), "한글  ");

        // Mixed: "A한" = 1 + 2 = 3 width
        assert_eq!(pad_to_width("A한", 5), "A한  ");

        // Already at or exceeds target
        assert_eq!(pad_to_width("한글", 4), "한글");
        assert_eq!(pad_to_width("한글", 3), "한글");
    }
}
