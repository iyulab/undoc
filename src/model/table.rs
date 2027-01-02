//! Table model structures.

use super::{Paragraph, RowVisibility};
use serde::{Deserialize, Serialize};
use unparser_shared::csv;

/// Horizontal alignment for table cells.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum CellAlignment {
    #[default]
    Left,
    Center,
    Right,
}

/// Vertical alignment for table cells.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum VerticalAlignment {
    #[default]
    Top,
    Middle,
    Bottom,
}

/// A cell in a table.
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct Cell {
    /// Cell content (paragraphs)
    #[serde(default)]
    pub content: Vec<Paragraph>,

    /// Nested tables within this cell
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub nested_tables: Vec<Table>,

    /// Horizontal span (colspan)
    #[serde(default = "default_span", skip_serializing_if = "is_default_span")]
    pub col_span: u32,

    /// Vertical span (rowspan)
    #[serde(default = "default_span", skip_serializing_if = "is_default_span")]
    pub row_span: u32,

    /// Horizontal alignment
    #[serde(default, skip_serializing_if = "is_default_cell_alignment")]
    pub alignment: CellAlignment,

    /// Vertical alignment
    #[serde(default, skip_serializing_if = "is_default_vertical_alignment")]
    pub vertical_alignment: VerticalAlignment,

    /// Whether this is a header cell
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub is_header: bool,

    /// Background color (hex)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub background: Option<String>,

    /// Resource id of the picture that fills the cell. A fill is not content: the cell's
    /// text stays its text and the image is only referenced from here.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_image: Option<String>,

    /// The comment attached to a worksheet cell. It is about the cell, not in it: the cell's
    /// text ([`Cell::plain_text`], CSV) is without it, and Markdown and text output write it
    /// after that text ([`Cell::text_with_comment`]).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment: Option<String>,

    /// The number a worksheet cell holds, when it shows one. The cell's text is the number as the
    /// sheet shows it: `3,500` for 3500, `007` for 7. A date and a time are not numbers here.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub number: Option<f64>,

    /// What the sheet shows, where that is not the cell's text. The text keeps the digits its
    /// format rounds off, `86.9166666666667%` under a format that shows `86.9%`, and all of a date
    /// whose format leaves out the year, the month or the day, `2024-05-09` under one that shows
    /// `9-May`; and it is a text the cell holds, without what the format puts around it. Empty
    /// where the sheet shows nothing. `None` also where the format does not say what is shown:
    /// `General`, whose digits follow the width of the column, a fraction, a date in another
    /// language's names. A whole date and a time are written in one form, and have none either.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub displayed: Option<String>,

    /// The cell holds a formula and the file no result for it: nobody has calculated the
    /// workbook since it was written. The cell has no text.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub uncalculated: bool,

    /// The cell holds an error, not a value: its text is the error as the sheet shows it
    /// (`#REF!`, `#DIV/0!`).
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub is_error: bool,

    /// The column a worksheet cell stands in, counted from 1 (column A). With the row's
    /// [`Row::sheet_row`] it is the cell's address.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub sheet_column: Option<u32>,

    /// The last row of a worksheet cell merged over more than one, by the number the sheet shows.
    /// [`Cell::row_span`] counts the table's rows, and the empty rows of a sheet are not among
    /// them.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub sheet_last_row: Option<u32>,
}

/// What a table was made from.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum TableSource {
    /// A table, or a worksheet.
    #[default]
    Table,
    /// The numbers behind a chart: a row for each category, a column for each series. No such
    /// table is seen in the document.
    Chart,
}

impl TableSource {
    fn is_table(&self) -> bool {
        *self == Self::Table
    }
}

fn default_span() -> u32 {
    1
}

fn is_default_span(n: &u32) -> bool {
    *n == 1
}

fn is_default_cell_alignment(a: &CellAlignment) -> bool {
    *a == CellAlignment::Left
}

fn is_default_vertical_alignment(a: &VerticalAlignment) -> bool {
    *a == VerticalAlignment::Top
}

impl Cell {
    /// Create a new empty cell.
    pub fn new() -> Self {
        Self {
            col_span: 1,
            row_span: 1,
            ..Default::default()
        }
    }

    /// Create a cell with text content.
    pub fn with_text(text: impl Into<String>) -> Self {
        Self {
            content: vec![Paragraph::with_text(text)],
            col_span: 1,
            row_span: 1,
            ..Default::default()
        }
    }

    /// Create a header cell with text.
    pub fn header(text: impl Into<String>) -> Self {
        Self {
            content: vec![Paragraph::with_text(text)],
            col_span: 1,
            row_span: 1,
            is_header: true,
            ..Default::default()
        }
    }

    /// Get the plain text content.
    pub fn plain_text(&self) -> String {
        self.content
            .iter()
            .map(|p| p.plain_text())
            .collect::<Vec<_>>()
            .join("\n")
    }

    /// The plain text, followed by the cell's comment as ` [Comment: ...]` when it has one.
    pub fn text_with_comment(&self) -> String {
        let mut text = self.plain_text();
        if let Some(comment) = &self.comment {
            text.push_str(&comment_as_shown(comment));
        }
        text
    }

    /// Check if this cell is empty: it has no content, no comment and no formula left uncalculated.
    pub fn is_empty(&self) -> bool {
        !self.uncalculated && self.comment.is_none() && self.content.iter().all(|p| p.is_empty())
    }

    /// Check if this cell spans multiple columns.
    pub fn has_col_span(&self) -> bool {
        self.col_span > 1
    }

    /// Check if this cell spans multiple rows.
    pub fn has_row_span(&self) -> bool {
        self.row_span > 1
    }

    /// Check if this cell has any spans.
    pub fn has_spans(&self) -> bool {
        self.col_span > 1 || self.row_span > 1
    }
}

/// A cell's comment as it is written after the cell's text.
pub(crate) fn comment_as_shown(comment: &str) -> String {
    format!(" [Comment: {comment}]")
}

/// A row in a table.
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct Row {
    /// Cells in this row
    #[serde(default)]
    pub cells: Vec<Cell>,

    /// Whether this is a header row
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub is_header: bool,

    /// Row height in twips (optional)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub height: Option<u32>,

    /// The row's number in its worksheet, counted from 1 as the sheet shows it. A worksheet's
    /// empty rows are not table rows, so a row's index does not say it. A cell says its column
    /// itself ([`Cell::sheet_column`]).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub sheet_row: Option<u32>,

    /// Whether the worksheet shows the row.
    #[serde(default, skip_serializing_if = "RowVisibility::is_visible")]
    pub visibility: RowVisibility,
}

impl Row {
    /// Create a new empty row.
    pub fn new() -> Self {
        Self::default()
    }

    /// Create a header row.
    pub fn header(cells: Vec<Cell>) -> Self {
        Self {
            cells,
            is_header: true,
            ..Self::default()
        }
    }

    /// Add a cell to this row.
    pub fn add_cell(&mut self, cell: Cell) {
        self.cells.push(cell);
    }

    /// Get the number of cells.
    pub fn len(&self) -> usize {
        self.cells.len()
    }

    /// Check if the row is empty — true when there are no cells or all cells are content-empty.
    pub fn is_empty(&self) -> bool {
        self.cells.is_empty() || self.cells.iter().all(|c| c.is_empty())
    }

    /// Get the effective column count (accounting for spans).
    pub fn effective_columns(&self) -> usize {
        self.cells.iter().map(|c| c.col_span as usize).sum()
    }
}

/// A table.
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct Table {
    /// Rows in this table
    #[serde(default)]
    pub rows: Vec<Row>,

    /// Column widths in twips (optional)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub column_widths: Option<Vec<u32>>,

    /// Table caption, or the title of the chart the table was made from. It is written before
    /// the table.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub caption: Option<String>,

    /// Table style ID
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_id: Option<String>,

    /// The columns the worksheet hides, counted from 1 (column A), in order. Their cells are in
    /// the rows like any others.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hidden_columns: Vec<u32>,

    /// What the table was made from; left out of the JSON for a table.
    #[serde(default, skip_serializing_if = "TableSource::is_table")]
    pub source: TableSource,
}

impl Table {
    /// The caption on one line; `None` when there is nothing in it.
    pub fn caption_line(&self) -> Option<String> {
        let caption = self.caption.as_deref()?;
        let line = caption.split_whitespace().collect::<Vec<_>>().join(" ");
        (!line.is_empty()).then_some(line)
    }

    /// Create a new empty table.
    pub fn new() -> Self {
        Self::default()
    }

    /// Add a row to this table.
    pub fn add_row(&mut self, row: Row) {
        self.rows.push(row);
    }

    /// Get the number of rows.
    pub fn row_count(&self) -> usize {
        self.rows.len()
    }

    /// Get the number of grid columns the table occupies: the furthest any cell reaches
    /// ([`unparser_shared::grid::place`]) — not the sum of a row's spans, since a vertical span
    /// from above pushes a row's cells rightward.
    pub fn column_count(&self) -> usize {
        self.placement().width
    }

    /// The grid column each cell starts in, one `Vec` per row, parallel to `row.cells`.
    ///
    /// A merge is recorded once, on the cell that owns it: the positions it covers —
    /// the tail of a horizontal span, and the columns a vertical span occupies in the
    /// rows below — have no `Cell` of their own. So a cell's index in its row is not its
    /// column once a vertical span from above sits to its left; this walks the spans to
    /// recover it ([`unparser_shared::grid::place`]). Every parser builds tables to that
    /// contract, and every renderer that needs a flat grid places cells with this.
    pub fn cell_columns(&self) -> Vec<Vec<usize>> {
        self.placement().columns
    }

    fn placement(&self) -> unparser_shared::grid::Placement {
        unparser_shared::grid::place(self.rows.iter().map(|row| {
            row.cells
                .iter()
                .map(|cell| unparser_shared::grid::Span::new(cell.row_span, cell.col_span))
        }))
    }

    /// Check if the table is empty.
    pub fn is_empty(&self) -> bool {
        self.rows.is_empty()
    }

    /// Check if the table has merged cells.
    pub fn has_merged_cells(&self) -> bool {
        self.rows
            .iter()
            .any(|r| r.cells.iter().any(|c| c.has_spans()))
    }

    /// Get the header rows.
    pub fn header_rows(&self) -> Vec<&Row> {
        self.rows.iter().filter(|r| r.is_header).collect()
    }

    /// Get the data rows (non-header).
    pub fn data_rows(&self) -> Vec<&Row> {
        self.rows.iter().filter(|r| !r.is_header).collect()
    }

    /// Get plain text representation.
    pub fn plain_text(&self) -> String {
        let mut text = String::new();
        for row in &self.rows {
            let cells: Vec<String> = row.cells.iter().map(|c| c.text_with_comment()).collect();
            text.push_str(&cells.join("\t"));
            text.push('\n');
        }
        text
    }

    /// The table as CSV ([RFC 4180](https://www.rfc-editor.org/rfc/rfc4180)): one record per
    /// row, in order, records ended by CRLF.
    ///
    /// A merged cell's text is in its top-left position and the positions it covers are
    /// empty, so every record has the same number of fields and a value is never counted
    /// twice. A field holding the delimiter, a quote or a line break is quoted, with quotes
    /// doubled; a cell's paragraphs are kept on their own lines inside it. A table nested in
    /// a cell is not part of the cell's text — it is a table of its own
    /// ([`Cell::nested_tables`]) -- and neither is a cell's comment ([`Cell::comment`]).
    ///
    /// ```
    /// use undoc::model::{Cell, Row, Table};
    ///
    /// let mut table = Table::new();
    /// table.add_row(Row::header(vec![Cell::header("Item"), Cell::header("Note")]));
    /// table.add_row(Row {
    ///     cells: vec![Cell::with_text("Bolt, M6"), Cell::with_text("He said \"no\"")],
    ///     ..Row::default()
    /// });
    /// assert_eq!(table.to_csv(), "Item,Note\r\n\"Bolt, M6\",\"He said \"\"no\"\"\"\r\n");
    /// ```
    pub fn to_csv(&self) -> String {
        self.to_delimited(',')
    }

    /// The table as delimited text, like [`Table::to_csv`] with `delimiter` between fields
    /// (`'\t'` for TSV).
    pub fn to_delimited(&self, delimiter: char) -> String {
        let rows = self.rows.iter().map(|row| {
            row.cells
                .iter()
                .map(|cell| csv::Cell::new(cell.plain_text(), cell.row_span, cell.col_span))
        });
        csv::to_delimited(rows, delimiter)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_cell_creation() {
        let cell = Cell::with_text("Hello");
        assert_eq!(cell.plain_text(), "Hello");
        assert!(!cell.is_empty());
        assert!(!cell.has_spans());
    }

    #[test]
    fn test_cell_spans() {
        let mut cell = Cell::with_text("Merged");
        cell.col_span = 2;
        cell.row_span = 3;
        assert!(cell.has_col_span());
        assert!(cell.has_row_span());
        assert!(cell.has_spans());
    }

    fn spanned(text: &str, col_span: u32, row_span: u32) -> Cell {
        Cell {
            col_span,
            row_span,
            ..Cell::with_text(text)
        }
    }

    #[test]
    fn test_cell_columns_follow_spans() {
        // | A (2 rows) | B (2 cols)  |
        // |            | c  | d      |
        // | e          | f  | g      |
        let mut table = Table::new();
        table.add_row(Row {
            cells: vec![spanned("A", 1, 2), spanned("B", 2, 1)],
            ..Row::new()
        });
        table.add_row(Row {
            cells: vec![Cell::with_text("c"), Cell::with_text("d")],
            ..Row::new()
        });
        table.add_row(Row {
            cells: vec![
                Cell::with_text("e"),
                Cell::with_text("f"),
                Cell::with_text("g"),
            ],
            ..Row::new()
        });
        assert_eq!(
            table.cell_columns(),
            vec![vec![0, 1], vec![1, 2], vec![0, 1, 2]]
        );
        assert_eq!(table.column_count(), 3);
    }

    #[test]
    fn test_a_declared_span_past_the_bound_does_not_size_the_table() {
        // A `w:gridSpan` is a decimal attribute; one cell declaring billions of columns must
        // not make every laid-out row that wide (`unparser_shared::grid::MAX_COL_SPAN`).
        let mut table = Table::new();
        table.add_row(Row {
            cells: vec![Cell {
                col_span: u32::MAX,
                ..Cell::with_text("wide")
            }],
            ..Row::new()
        });
        assert_eq!(
            table.column_count(),
            unparser_shared::grid::MAX_COL_SPAN as usize
        );
        assert!(table.to_csv().len() < 2_000);
    }

    #[test]
    fn test_column_count_includes_columns_pushed_right_by_a_vertical_span() {
        // Row 2 sums to two columns but starts in column 1.
        let mut table = Table::new();
        table.add_row(Row {
            cells: vec![spanned("A", 1, 2), Cell::with_text("b")],
            ..Row::new()
        });
        table.add_row(Row {
            cells: vec![Cell::with_text("c"), Cell::with_text("d")],
            ..Row::new()
        });
        assert_eq!(table.column_count(), 3);
    }

    #[test]
    fn test_row_creation() {
        let mut row = Row::new();
        row.add_cell(Cell::with_text("A"));
        row.add_cell(Cell::with_text("B"));
        assert_eq!(row.len(), 2);
        assert_eq!(row.effective_columns(), 2);
    }

    #[test]
    fn test_row_with_spans() {
        let mut row = Row::new();
        let mut cell = Cell::with_text("Merged");
        cell.col_span = 2;
        row.add_cell(cell);
        row.add_cell(Cell::with_text("Single"));
        assert_eq!(row.len(), 2);
        assert_eq!(row.effective_columns(), 3);
    }

    #[test]
    fn test_table_creation() {
        let mut table = Table::new();
        let mut header = Row::new();
        header.add_cell(Cell::header("Name"));
        header.add_cell(Cell::header("Value"));
        header.is_header = true;
        table.add_row(header);

        let mut row = Row::new();
        row.add_cell(Cell::with_text("foo"));
        row.add_cell(Cell::with_text("bar"));
        table.add_row(row);

        assert_eq!(table.row_count(), 2);
        assert_eq!(table.column_count(), 2);
        assert_eq!(table.header_rows().len(), 1);
        assert_eq!(table.data_rows().len(), 1);
    }

    #[test]
    fn test_table_has_merged_cells() {
        let mut table = Table::new();
        let mut row = Row::new();
        row.add_cell(Cell::with_text("Normal"));
        table.add_row(row);
        assert!(!table.has_merged_cells());

        let mut row2 = Row::new();
        let mut merged = Cell::with_text("Merged");
        merged.col_span = 2;
        row2.add_cell(merged);
        table.add_row(row2);
        assert!(table.has_merged_cells());
    }

    #[test]
    fn test_table_plain_text() {
        let mut table = Table::new();
        let mut row = Row::new();
        row.add_cell(Cell::with_text("A1"));
        row.add_cell(Cell::with_text("B1"));
        table.add_row(row);

        let text = table.plain_text();
        assert!(text.contains("A1"));
        assert!(text.contains("B1"));
    }

    #[test]
    fn test_row_is_empty_with_content_empty_cells() {
        let mut row = Row::new();
        row.add_cell(Cell::new()); // empty cell, no text
        row.add_cell(Cell::new());
        // Row has cells but all are content-empty — should be considered empty
        assert!(
            row.is_empty(),
            "row with only empty cells should be is_empty()"
        );
    }

    #[test]
    fn test_row_is_empty_false_when_cell_has_content() {
        let mut row = Row::new();
        row.add_cell(Cell::with_text("hello"));
        assert!(!row.is_empty());
    }

    #[test]
    fn test_row_is_empty_true_with_no_cells() {
        let row = Row::new();
        assert!(row.is_empty());
    }

    fn row(cells: Vec<Cell>) -> Row {
        Row {
            cells,
            ..Row::default()
        }
    }

    fn spanning(text: &str, row_span: u32, col_span: u32) -> Cell {
        Cell {
            row_span,
            col_span,
            ..Cell::with_text(text)
        }
    }

    #[test]
    fn to_csv_lays_merged_cells_on_their_grid() {
        // A vertical merge owns column 0 in the row below, which has no cell for it.
        let mut table = Table::new();
        table.add_row(row(vec![spanning("Region", 2, 1), spanning("Sales", 1, 2)]));
        table.add_row(row(vec![Cell::with_text("2024"), Cell::with_text("2025")]));
        table.add_row(row(vec![
            Cell::with_text("North"),
            Cell::with_text("10"),
            Cell::with_text("12"),
        ]));
        assert_eq!(
            table.to_csv(),
            "Region,Sales,\r\n,2024,2025\r\nNorth,10,12\r\n"
        );
    }

    #[test]
    fn to_csv_keeps_a_cells_paragraphs_and_leaves_nested_tables_out() {
        let mut cell = Cell::with_text("first");
        cell.content.push(Paragraph::with_text("second"));
        let mut inner = Table::new();
        inner.add_row(row(vec![Cell::with_text("inner")]));
        cell.nested_tables.push(inner);
        let mut table = Table::new();
        table.add_row(row(vec![cell, Cell::with_text("x\ty")]));
        assert_eq!(table.to_csv(), "\"first\nsecond\",x\ty\r\n");
        assert_eq!(table.to_delimited('\t'), "\"first\nsecond\"\t\"x\ty\"\r\n");
    }
}
