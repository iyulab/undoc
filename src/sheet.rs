//! Assembling a worksheet's cells into a table — shared by the spreadsheet readers.
//!
//! A worksheet arrives as rows of positioned cells plus a list of merged ranges, whatever its
//! file format. Turning that into the model's [`Table`] is the same work for every format:
//! fill the positions a row skips, record each merge once on the cell that owns it, drop the
//! positions a merge covers, trim the empty edges, and keep row spans within the rows that are
//! actually there. Each reader supplies cells; this does the rest.

use std::collections::{BTreeMap, HashSet};

use crate::model::{Cell, Row, RowVisibility, Table};

/// One merged range, in 0-based columns and 1-based sheet rows.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct MergeRange {
    pub left: u32,
    pub top: u32,
    pub right: u32,
    pub bottom: u32,
}

/// What a worksheet does not show of its grid.
#[derive(Debug, Default)]
pub(crate) struct Unshown {
    /// Hidden rows known before the rows are read, by 1-based number. A format that says it on
    /// the row itself calls [`SheetTableBuilder::hide_row`] instead.
    pub rows: HashSet<u32>,
    /// The rows under each filter in force, first and last, 1-based and without its header row.
    pub filtered: Vec<(u32, u32)>,
    /// Hidden columns, first and last, 1-based.
    pub columns: Vec<(u32, u32)>,
    /// Whether the cells that hold a zero are shown empty. The reader marks them.
    pub zeros: bool,
}

/// What a sheet position is with respect to the merged ranges.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Coverage {
    /// Not inside any merge.
    Free,
    /// Where a merge gets the cell that owns it, with the merge's last column and row: its
    /// top-left position, or its first column in a lower row when the rows above wrote no cell
    /// for it.
    Origin(u32, u32),
    /// Anywhere else inside a merge — the model has no cell here.
    Covered,
}

/// A sheet's merged ranges, queried row by row.
///
/// Worksheets list their rows in ascending order, so only the ranges spanning the current
/// row are kept at hand; a sheet with thousands of merges does not cost a scan of all of
/// them per cell, and a range spanning whole columns costs nothing per position.
struct SheetMerges {
    /// Sorted by `top`.
    ranges: Vec<MergeRange>,
    /// Whether each range has the cell that owns it.
    owned: Vec<bool>,
    next: usize,
    /// Indices into `ranges`.
    active: Vec<usize>,
    row: u32,
}

impl SheetMerges {
    fn new(mut ranges: Vec<MergeRange>) -> Self {
        ranges.sort_by_key(|r| r.top);
        Self {
            owned: vec![false; ranges.len()],
            ranges,
            next: 0,
            active: Vec::new(),
            row: 0,
        }
    }

    fn seek(&mut self, row: u32) {
        if row == self.row {
            return;
        }
        if row < self.row {
            // Out-of-order rows (not written by Excel, but not rejected either): start over.
            self.next = 0;
            self.active.clear();
        }
        self.row = row;
        self.active.retain(|&i| self.ranges[i].bottom >= row);
        while let Some(r) = self.ranges.get(self.next).copied() {
            if r.top > row {
                break;
            }
            if r.bottom >= row {
                self.active.push(self.next);
            }
            self.next += 1;
        }
    }

    /// Coverage of `(col, row)`.
    fn at(&mut self, col: u32, row: u32) -> Coverage {
        match self.find(col, row) {
            None => Coverage::Free,
            Some(i) if self.ranges[i].left == col && !self.owned[i] => {
                Coverage::Origin(self.ranges[i].right, self.ranges[i].bottom)
            }
            Some(_) => Coverage::Covered,
        }
    }

    /// Whether `(col, row)` is the top-left position of the merge it is in, or in none.
    fn shows_its_value(&mut self, col: u32, row: u32) -> bool {
        self.find(col, row)
            .is_none_or(|i| (self.ranges[i].left, self.ranges[i].top) == (col, row))
    }

    /// The merge at `(col, row)` has the cell that owns it.
    fn set_owned(&mut self, col: u32, row: u32) {
        if let Some(i) = self.find(col, row) {
            self.owned[i] = true;
        }
    }

    fn find(&mut self, col: u32, row: u32) -> Option<usize> {
        self.seek(row);
        let inside = |&i: &usize| (self.ranges[i].left..=self.ranges[i].right).contains(&col);
        self.active.iter().copied().find(inside)
    }
}

/// Builds a [`Table`] from a worksheet's rows, one row and one cell at a time.
pub(crate) struct SheetTableBuilder {
    table: Table,
    merges: SheetMerges,
    /// The comments not yet written, by `(1-based sheet row, 0-based column)`. One is taken out
    /// when its cell is placed; one whose cell or row the worksheet does not write gets a cell of
    /// its own on the way past.
    comments: BTreeMap<(u32, u32), String>,
    unshown: Unshown,
    /// The row being read, its sheet row number, and the next grid column not yet
    /// accounted for in it.
    row: Option<Row>,
    sheet_row: Option<u32>,
    next_col: u32,
    /// Where a cell without a position stands: the column after the last one the worksheet
    /// writes, whether or not that one gave the row a cell, and the row after the last.
    following: (u32, u32),
}

impl SheetTableBuilder {
    /// `comments` are keyed by `(1-based sheet row, 0-based column)`.
    pub fn new(
        merges: Vec<MergeRange>,
        comments: BTreeMap<(u32, u32), String>,
        unshown: Unshown,
    ) -> Self {
        Self {
            table: Table::new(),
            merges: SheetMerges::new(merges),
            comments,
            unshown,
            row: None,
            sheet_row: None,
            next_col: 0,
            following: (0, 1),
        }
    }

    /// Whether the row being read is the table's first — its cells are header cells.
    pub fn in_first_row(&self) -> bool {
        self.table.rows.is_empty()
    }

    /// Begin a row. `sheet_row` is its 1-based sheet row number, when the format states it.
    pub fn start_row(&mut self, sheet_row: Option<u32>) {
        self.end_row();
        if let Some(sheet_row) = sheet_row {
            self.write_comment_rows(sheet_row);
        }
        self.open_row(sheet_row);
    }

    /// The row being read is a hidden one.
    #[cfg(feature = "xlsx")]
    pub fn hide_row(&mut self) {
        if let Some(row) = self.row.as_mut() {
            row.visibility = RowVisibility::Hidden;
        }
    }

    fn open_row(&mut self, sheet_row: Option<u32>) {
        self.row = Some(Row {
            is_header: self.in_first_row(),
            ..Row::new()
        });
        self.sheet_row = sheet_row;
        self.next_col = 0;
        self.following.0 = 0;
    }

    /// Write the rows before `end` that only hold comments.
    fn write_comment_rows(&mut self, end: u32) {
        while let Some((&(row, _), _)) = self.comments.range(..(end, 0)).next() {
            self.open_row(Some(row));
            self.end_row();
        }
    }

    /// Write the comments of the row being read that stand before `end` on cells of their own.
    fn write_comment_cells(&mut self, end: u32) {
        let Some(row) = self.sheet_row else {
            return;
        };
        while let Some((&at, _)) = self.comments.range((row, 0)..(row, end)).next() {
            let cell = Cell {
                comment: self.comments.remove(&at),
                is_header: self.in_first_row(),
                ..Cell::new()
            };
            self.place_cell(cell, at.1, row);
        }
    }

    /// Finish the row being read, if any.
    pub fn end_row(&mut self) {
        if self.row.is_some() {
            let row = *self.sheet_row.get_or_insert(self.following.1);
            self.following.1 = row.saturating_add(1);
            self.write_comment_cells(u32::MAX);
        }
        if let Some(mut row) = self.row.take() {
            row.sheet_row = self.sheet_row;
            if let Some(number) = self.sheet_row {
                let under = |&(first, last): &(u32, u32)| (first..=last).contains(&number);
                if self.unshown.rows.contains(&number) {
                    row.visibility = RowVisibility::Hidden;
                }
                if !row.visibility.is_visible() && self.unshown.filtered.iter().any(under) {
                    row.visibility = RowVisibility::Filtered;
                }
            }
            self.table.add_row(row);
        }
    }

    /// Append a cell to the row being read, honouring the merged ranges.
    ///
    /// The model records a merge once, on the cell that owns it ([`Table::cell_columns`]):
    /// the owner gets `col_span`/`row_span` and the positions it covers get no cell. A
    /// worksheet may write a cell for a covered position (Excel does when it is styled), and
    /// omits positions that are neither styled nor filled. So gaps are filled up to the
    /// cell's column — skipping covered positions, giving an unwritten merge owner its spans
    /// — and a covered cell is dropped; its value is one Excel no longer shows.
    ///
    /// `at` is `(0-based column, 1-based sheet row)`; a cell without a position stands
    /// after the last one, a row without a number under the last one (ECMA-376 Part 1, 18.3.1.4
    /// and 18.3.1.73). Gap reconstruction stays inside the current row, up to the highest column
    /// holding content or a merge. This is not whole-sheet densification.
    pub fn place(&mut self, mut cell: Cell, at: Option<(u32, u32)>) {
        if self.row.is_none() {
            return;
        }
        let (col, ref_row) = at.unwrap_or(self.following);
        self.following.0 = col.saturating_add(1);
        let sheet_row = *self.sheet_row.get_or_insert(ref_row);
        self.write_comment_cells(col);
        cell.comment = self.comments.remove(&(sheet_row, col));
        self.place_cell(cell, col, sheet_row);
    }

    fn place_cell(&mut self, cell: Cell, col: u32, sheet_row: u32) {
        let is_header = self.in_first_row();
        if self.row.is_none() {
            return;
        }

        // A cell with no content that owns no merge adds nothing a reader sees, but filling
        // the row up to it does: one styled empty cell at `XFD` would cost 16 384 cells, in
        // every row that has one. Its column is left to the next cell with content, which
        // fills the gap exactly as before; if none comes, the trailing-column trim would
        // have dropped it anyway.
        if cell.is_empty() && !matches!(self.merges.at(col, sheet_row), Coverage::Origin(..)) {
            return;
        }

        for gap in self.next_col..col {
            let empty = Cell {
                is_header,
                ..Cell::new()
            };
            self.push_cell(empty, gap, sheet_row);
        }
        self.next_col = self.next_col.max(col + 1);

        // A merge shows the value of its top-left position only.
        let cell = if self.merges.shows_its_value(col, sheet_row) {
            cell
        } else {
            Cell {
                is_header,
                ..Cell::new()
            }
        };
        self.push_cell(cell, col, sheet_row);
    }

    /// Add `cell` at its position to the row, unless a merge covers the position.
    fn push_cell(&mut self, mut cell: Cell, col: u32, sheet_row: u32) {
        match self.merges.at(col, sheet_row) {
            Coverage::Covered => return,
            Coverage::Free => {}
            Coverage::Origin(right, bottom) => {
                self.merges.set_owned(col, sheet_row);
                cell.col_span = right - col + 1;
                cell.row_span = bottom - sheet_row + 1;
                cell.sheet_last_row = (bottom > sheet_row).then_some(bottom);
            }
        }
        cell.sheet_column = Some(col + 1);
        if let Some(row) = self.row.as_mut() {
            row.cells.push(cell);
        }
    }

    /// The table, with its empty edges trimmed and its row spans clamped.
    pub fn finish(mut self) -> Table {
        self.end_row();
        self.write_comment_rows(u32::MAX);
        let mut table = self.table;

        // Trim trailing rows where every cell is content-empty (no text, no value).
        // These arise from formatting-only rows, deleted-but-kept rows, and conditional
        // formatting applied to entire columns — all common causes of massive row inflation.
        while table.rows.last().is_some_and(|r| r.is_empty()) {
            table.rows.pop();
        }

        // Trim trailing columns where every row has empty cells: keep up to the rightmost
        // grid column any content reaches. Measured on the grid, not by index in the row —
        // a row under a vertical merge has fewer cells than columns.
        let columns = table.cell_columns();
        let keep = columns
            .iter()
            .zip(&table.rows)
            .flat_map(|(cols, row)| {
                cols.iter()
                    .zip(&row.cells)
                    .filter(|(_, c)| !c.is_empty())
                    .map(|(&col, c)| col + c.col_span.max(1) as usize)
            })
            .max();
        if let Some(keep) = keep {
            for (cols, row) in columns.iter().zip(&mut table.rows) {
                let kept = cols.iter().take_while(|&&col| col < keep).count();
                row.cells.truncate(kept);
            }
            // Only the columns the table has: sheets hide the thousands past their last one too.
            let mut ranges = std::mem::take(&mut self.unshown.columns);
            ranges.sort_unstable();
            let mut next = 1;
            for (first, last) in ranges {
                let last = last.min(keep as u32);
                table.hidden_columns.extend(first.max(next)..=last);
                next = next.max(last + 1);
            }
        }

        clamp_row_spans(&mut table);
        table
    }
}

/// Bring each merge owner's `row_span` down to the table rows it actually covers.
///
/// A merge's extent is in sheet rows, but the table holds only the rows the worksheet
/// writes — an empty row inside a merge may be omitted, and trailing empty rows are
/// trimmed. A span left counting rows that are not there would push cells of later
/// rows out from under their headings.
fn clamp_row_spans(table: &mut Table) {
    let sheet_rows: Vec<Option<u32>> = table.rows.iter().map(|row| row.sheet_row).collect();
    for i in 0..table.rows.len() {
        let Some(top) = sheet_rows.get(i).copied().flatten() else {
            continue;
        };
        let below = &sheet_rows[i..];
        for cell in &mut table.rows[i].cells {
            if cell.row_span <= 1 {
                continue;
            }
            let bottom = top + cell.row_span - 1;
            let present = below
                .iter()
                .take_while(|r| r.is_none_or(|r| r <= bottom))
                .count();
            cell.row_span = present.max(1) as u32;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn an_empty_cell_far_right_does_not_fill_the_row() {
        let mut builder = SheetTableBuilder::new(Vec::new(), BTreeMap::new(), Unshown::default());
        builder.start_row(Some(1));
        builder.place(Cell::with_text("a"), Some((0, 1)));
        builder.place(Cell::new(), Some((16_383, 1)));
        // Inspected before `finish`, whose trim would hide an allocation that already happened.
        assert_eq!(builder.row.as_ref().unwrap().cells.len(), 1);
        let table = builder.finish();
        assert_eq!(table.rows[0].cells.len(), 1);
    }

    #[test]
    fn an_empty_cell_between_contents_keeps_its_column() {
        let mut builder = SheetTableBuilder::new(Vec::new(), BTreeMap::new(), Unshown::default());
        builder.start_row(Some(1));
        builder.place(Cell::with_text("a"), Some((0, 1)));
        builder.place(Cell::new(), Some((2, 1)));
        builder.place(Cell::with_text("e"), Some((4, 1)));
        let table = builder.finish();
        let texts: Vec<String> = table.rows[0].cells.iter().map(|c| c.plain_text()).collect();
        assert_eq!(texts, ["a", "", "", "", "e"]);
    }

    #[test]
    fn an_empty_merge_owner_still_takes_its_place() {
        let merge = MergeRange {
            left: 2,
            right: 3,
            top: 1,
            bottom: 1,
        };
        let mut builder = SheetTableBuilder::new(vec![merge], BTreeMap::new(), Unshown::default());
        builder.start_row(Some(1));
        builder.place(Cell::with_text("a"), Some((0, 1)));
        builder.place(Cell::new(), Some((2, 1)));
        builder.place(Cell::with_text("e"), Some((4, 1)));
        let table = builder.finish();
        let spans: Vec<u32> = table.rows[0].cells.iter().map(|c| c.col_span).collect();
        assert_eq!(spans, [1, 1, 2, 1]);
    }

    /// Each row as its sheet row, then `address column + text`, with `*n` after the owner of a
    /// merge down to row `n`.
    fn addressed(table: &Table) -> Vec<String> {
        let cell = |c: &Cell| {
            let end = c.sheet_last_row.map(|n| format!("*{n}"));
            let column = c.sheet_column.unwrap();
            format!(" {column}{}{}", c.plain_text(), end.unwrap_or_default())
        };
        let row = |r: &Row| r.cells.iter().map(cell).collect::<String>();
        let rows = table.rows.iter();
        rows.map(|r| format!("{}:{}", r.sheet_row.unwrap(), row(r)))
            .collect()
    }

    fn merged_down(left: u32, right: u32, top: u32, bottom: u32) -> MergeRange {
        MergeRange {
            left,
            top,
            right,
            bottom,
        }
    }

    #[test]
    fn a_merge_no_cell_is_written_for_still_takes_its_columns() {
        let merges = vec![merged_down(0, 1, 2, 5)];
        let mut builder = SheetTableBuilder::new(merges, BTreeMap::new(), Unshown::default());
        builder.start_row(Some(1));
        builder.place(Cell::with_text("a"), Some((0, 1)));
        builder.start_row(Some(2));
        builder.start_row(Some(3));
        builder.place(Cell::with_text("unseen"), Some((0, 3)));
        builder.place(Cell::with_text("c"), Some((2, 3)));
        builder.start_row(Some(5));
        builder.place(Cell::with_text("d"), Some((2, 5)));
        let table = builder.finish();
        assert_eq!(addressed(&table), ["1: 1a", "2:", "3: 1*5 3c", "5: 3d"]);
        assert_eq!(table.rows[2].cells[0].row_span, 2);
        assert_eq!(table.cell_columns(), [vec![0], vec![], vec![0, 2], vec![2]]);
    }

    #[test]
    fn a_merge_over_a_row_the_sheet_does_not_write_says_its_last_row() {
        let merges = vec![merged_down(0, 0, 2, 6)];
        let mut builder = SheetTableBuilder::new(merges, BTreeMap::new(), Unshown::default());
        builder.start_row(Some(2));
        builder.place(Cell::with_text("a"), Some((0, 2)));
        for row in [3, 5, 6] {
            builder.start_row(Some(row));
            builder.place(Cell::with_text("b"), Some((1, row)));
        }
        let table = builder.finish();
        assert_eq!(addressed(&table), ["2: 1a*6", "3: 2b", "5: 2b", "6: 2b"]);
        assert_eq!(table.rows[0].cells[0].row_span, 4);
    }

    #[test]
    fn a_cell_without_a_position_stands_after_the_last_one() {
        let mut builder = SheetTableBuilder::new(Vec::new(), BTreeMap::new(), Unshown::default());
        builder.start_row(Some(4));
        builder.place(Cell::new(), Some((0, 4)));
        builder.place(Cell::new(), None);
        builder.place(Cell::with_text("c"), None);
        builder.start_row(None);
        builder.place(Cell::with_text("a"), None);
        builder.place(Cell::with_text("b"), None);
        builder.start_row(None);
        builder.place(Cell::with_text("d"), Some((3, 9)));
        let table = builder.finish();
        assert_eq!(addressed(&table), ["4: 1 2 3c", "5: 1a 2b", "9: 1 2 3 4d"]);
    }

    #[test]
    fn a_comment_gets_the_cell_or_the_row_the_sheet_does_not_write() {
        let comments = [(1, 0), (3, 0), (3, 1), (3, 3), (4, 1), (9, 2)];
        let comments = comments.map(|(row, col)| ((row, col), format!("{row},{col}")));
        let mut builder = SheetTableBuilder::new(Vec::new(), comments.into(), Unshown::default());
        builder.start_row(Some(3));
        builder.place(Cell::with_text("b"), Some((1, 3)));
        builder.place(Cell::with_text("e"), Some((4, 3)));
        builder.start_row(Some(6));
        builder.place(Cell::with_text("f"), Some((0, 6)));
        let table = builder.finish();
        let rows: Vec<_> = table
            .rows
            .iter()
            .map(|r| {
                let cells: Vec<_> = r.cells.iter().map(|c| c.text_with_comment()).collect();
                (r.sheet_row.unwrap(), cells.join("|"))
            })
            .collect();
        let expected = [
            (1, " [Comment: 1,0]"),
            (3, " [Comment: 3,0]|b [Comment: 3,1]|| [Comment: 3,3]|e"),
            (4, "| [Comment: 4,1]"),
            (6, "f"),
            (9, "|| [Comment: 9,2]"),
        ];
        assert_eq!(rows, expected.map(|(n, text)| (n, text.to_string())));
        assert!(table.rows[0].is_header && !table.rows[1].is_header);
    }
}
