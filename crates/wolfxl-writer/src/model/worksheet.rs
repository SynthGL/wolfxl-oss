//! Worksheet data — rows, cells, merges, freeze, and all sheet-scope features.

use std::collections::BTreeMap;

use super::cell::{WriteCell, WriteCellValue};
use super::chart::Chart;
use super::comment::Comment;
use super::conditional::ConditionalFormat;
use super::image::SheetImage;
use super::table::Table;
use super::threaded_comment::ThreadedComment;
use super::validation::DataValidation;
use crate::refs;

/// One compact contiguous run of cells queued in row-major order.
///
/// Dense rows avoid one tree node per eager cell. Later entries in
/// [`Worksheet::rows`] remain the sparse edit overlay and take precedence at
/// emission time.
#[derive(Debug, Clone)]
pub(crate) struct DenseRow {
    pub(crate) row: u32,
    pub(crate) first_col: u32,
    pub(crate) cells: Vec<WriteCell>,
    pub(crate) emittable_cells: u32,
}

/// A single worksheet within a workbook.
///
/// `BTreeMap` row/cell keys are deliberate: OOXML requires rows inside
/// `<sheetData>` to be sorted ascending by `r`, and cells inside each
/// `<row>` to be sorted ascending by column letter. Using `BTreeMap`
/// means the emitter iterates them in the right order without an
/// explicit pre-sort pass.
///
/// **Streaming mode** ([`Worksheet::streaming`] = `Some`) skips the
/// `BTreeMap` entirely. Rows are encoded straight into a per-sheet
/// temp file as they arrive; `<sheetData>` is then spliced from that
/// file at save time. Streaming and eager are mutually exclusive on a
/// per-sheet basis — `Workbook(write_only=True)` makes every sheet
/// streaming. `Worksheet` is intentionally not `Clone` because the
/// open temp-file handle inside [`StreamingSheet`] cannot be safely
/// duplicated; in practice nothing in the writer crate clones
/// worksheets (each pyclass call mutates in place).
#[derive(Debug)]
pub struct Worksheet {
    /// Sheet display name. Maximum 31 chars; `/\?*[]:` must be stripped
    /// before reaching here. See [`crate::refs::sanitize_sheet_name`].
    pub name: String,

    /// Sparse row storage, keyed by 1-based row index.
    pub rows: BTreeMap<u32, Row>,

    /// Compact monotonic eager rows with sparse last-write-wins overlays.
    pub(crate) dense_rows: Vec<DenseRow>,

    /// Ranges of cells merged into one visual cell.
    pub merges: Vec<Merge>,

    /// The freeze or split pane configuration, if any.
    pub freeze: Option<FreezePane>,
    pub split: Option<SplitPane>,

    /// Column metadata: widths, hidden flags, style defaults.
    /// Keyed by 1-based column index.
    pub columns: BTreeMap<u32, Column>,

    /// Cell-scope hyperlinks. Keyed by A1 reference (e.g. `"A1"`).
    pub hyperlinks: BTreeMap<String, Hyperlink>,

    /// Cell comments. Keyed by A1 reference. Author insertion order
    /// is preserved by the `IndexMap` inside the workbook-level emitter.
    pub comments: BTreeMap<String, Comment>,

    /// Threaded comments (RFC-068 / G08). Flat OOXML-shaped list — replies
    /// are siblings of their parent linked via [`ThreadedComment::parent_id`].
    /// Order is the on-disk emit order: top-level first, then replies in
    /// insertion order. Empty by default.
    pub threaded_comments: Vec<ThreadedComment>,

    /// Conditional formatting blocks. Order is preserved (Excel honors
    /// first-matching priority).
    pub conditional_formats: Vec<ConditionalFormat>,

    /// Data validation rules. Order is preserved.
    pub validations: Vec<DataValidation>,

    /// Tables (`<table>` OOXML, not HTML tables) — named structured ranges.
    pub tables: Vec<Table>,

    /// Print area, stored as a range reference string (e.g. `"A1:D20"`).
    /// Written both into `<definedNames>` at workbook scope and into the
    /// sheet's `<pageSetup>`-adjacent blocks.
    pub print_area: Option<String>,

    /// Whether the sheet tab is visible, hidden, or very-hidden.
    pub visibility: SheetVisibility,

    /// Images attached to this sheet via `ws.add_image(img, anchor)`.
    /// Drained at emit time into
    /// `xl/drawings/drawingN.xml` + `xl/media/imageN.<ext>`.
    pub images: Vec<SheetImage>,

    /// Charts attached to this sheet. Each chart becomes one
    /// `xl/charts/chartN.xml` part referenced from the sheet's drawing
    /// via `<xdr:graphicFrame>`. A sheet can mix images and charts in a
    /// single drawing.
    pub charts: Vec<Chart>,

    /// Pre-emitted `<autoFilter>` block bytes. The native writer does not
    /// run filter evaluation (no existing-cell read-back path); it just
    /// splices the XML at slot 11 of the worksheet element. Modify mode
    /// runs evaluation in the patcher instead.
    ///
    /// `None` (default) → no `<autoFilter>` block emitted. The
    /// caller (workbook-level coordinator) sets this from the
    /// Python `ws.auto_filter.to_rust_dict()` and Rust
    /// `wolfxl_autofilter::emit::emit`.
    pub auto_filter_xml: Option<Vec<u8>>,

    /// Optional `<sheetView>` override. When set, the native writer's
    /// `<sheetViews>` slot uses the typed spec instead of the legacy
    /// hardcoded freeze-pane path. `None` keeps the default sheet view plus
    /// `Worksheet.freeze` / `Worksheet.split` pane mapping.
    pub views: Option<crate::parse::sheet_setup::SheetViewSpec>,

    /// `<sheetProtection>` slot 8.
    pub protection: Option<crate::parse::sheet_setup::SheetProtectionSpec>,

    /// `<pageMargins>` slot 21. Overrides the default margins.
    pub page_margins: Option<crate::parse::sheet_setup::PageMarginsSpec>,

    /// `<printOptions>` slot 20.
    pub print_options: Option<crate::parse::sheet_setup::PrintOptionsSpec>,

    /// `<pageSetup>` slot 22.
    pub page_setup: Option<crate::parse::sheet_setup::PageSetupSpec>,

    /// `<headerFooter>` slot 23.
    pub header_footer: Option<crate::parse::sheet_setup::HeaderFooterSpec>,

    /// `<rowBreaks>` slot 24. `None` means no row-breaks element is emitted.
    pub row_breaks: Option<crate::parse::page_breaks::PageBreakList>,

    /// `<colBreaks>` slot 25. `None` means no col-breaks element is emitted.
    pub col_breaks: Option<crate::parse::page_breaks::PageBreakList>,

    /// `<sheetFormatPr>` slot 4. `None` means the writer keeps the legacy
    /// `<sheetFormatPr defaultRowHeight="15"/>` emit path.
    pub sheet_format: Option<crate::parse::page_breaks::SheetFormatProperties>,

    /// Streaming write_only state (G20 / RFC-073). `None` for normal
    /// eager-mode sheets — the entire `BTreeMap<u32, Row>` workflow
    /// applies. `Some(...)` flips this sheet into bounded-memory
    /// append-only mode: each call to `append_streaming_row` writes
    /// straight to the per-sheet temp file, and
    /// [`crate::emit::sheet_xml::emit`] splices that file into the
    /// `<sheetData>` slot at save time.
    pub streaming: Option<crate::streaming::StreamingSheet>,
}

impl Worksheet {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            rows: BTreeMap::new(),
            dense_rows: Vec::new(),
            merges: Vec::new(),
            freeze: None,
            split: None,
            columns: BTreeMap::new(),
            hyperlinks: BTreeMap::new(),
            comments: BTreeMap::new(),
            threaded_comments: Vec::new(),
            conditional_formats: Vec::new(),
            validations: Vec::new(),
            tables: Vec::new(),
            print_area: None,
            visibility: SheetVisibility::Visible,
            images: Vec::new(),
            charts: Vec::new(),
            auto_filter_xml: None,
            views: None,
            protection: None,
            page_margins: None,
            print_options: None,
            page_setup: None,
            header_footer: None,
            row_breaks: None,
            col_breaks: None,
            sheet_format: None,
            streaming: None,
        }
    }

    /// Set a cell by 1-based row/column. Any row in between is left untouched.
    pub fn set_cell(&mut self, row: u32, col: u32, cell: WriteCell) {
        self.rows.entry(row).or_default().cells.insert(col, cell);
    }

    /// Materialize one sparse overlay cell while preserving a dense value.
    pub fn cell_for_overlay(&mut self, row: u32, col: u32) -> &mut WriteCell {
        let dense = self.dense_cell(row, col).cloned();
        self.rows
            .entry(row)
            .or_default()
            .cells
            .entry(col)
            .or_insert_with(|| {
                dense.unwrap_or_else(|| WriteCell {
                    value: WriteCellValue::Blank,
                    style_id: None,
                })
            })
    }

    /// Append one contiguous row segment after every committed coordinate.
    pub fn append_dense_row(
        &mut self,
        row: u32,
        first_col: u32,
        cells: Vec<WriteCell>,
    ) -> Result<(), String> {
        if cells.is_empty() {
            return Err("dense writer row must not be empty".to_string());
        }
        let last_col = first_col
            .checked_add(cells.len() as u32 - 1)
            .ok_or_else(|| "dense writer row column overflow".to_string())?;
        if row == 0 || row > refs::MAX_ROW || first_col == 0 || last_col > refs::MAX_COL {
            return Err(format!(
                "dense writer row ({row}, {first_col}..={last_col}) is outside worksheet bounds"
            ));
        }
        if self
            .dense_tail()
            .is_some_and(|tail| (row, first_col) <= tail)
        {
            return Err("dense writer rows must be appended in coordinate order".to_string());
        }
        let emittable_cells = cells
            .iter()
            .filter(|cell| !matches!(cell.value, WriteCellValue::Blank) || cell.style_id.is_some())
            .count() as u32;
        self.dense_rows.push(DenseRow {
            row,
            first_col,
            cells,
            emittable_cells,
        });
        Ok(())
    }

    pub fn dense_tail(&self) -> Option<(u32, u32)> {
        let dense = self.dense_rows.last()?;
        Some((dense.row, dense.first_col + dense.cells.len() as u32 - 1))
    }

    pub fn dense_cell(&self, row: u32, col: u32) -> Option<&WriteCell> {
        let index = self
            .dense_rows
            .binary_search_by(|dense| {
                let end_col = dense.first_col + dense.cells.len() as u32 - 1;
                if dense.row < row || (dense.row == row && end_col < col) {
                    std::cmp::Ordering::Less
                } else if dense.row > row || dense.first_col > col {
                    std::cmp::Ordering::Greater
                } else {
                    std::cmp::Ordering::Equal
                }
            })
            .ok()?;
        let dense = &self.dense_rows[index];
        dense.cells.get((col - dense.first_col) as usize)
    }

    /// Read the logical cell after applying the sparse last-write-wins overlay.
    pub fn cell(&self, row: u32, col: u32) -> Option<&WriteCell> {
        self.rows
            .get(&row)
            .and_then(|row| row.cells.get(&col))
            .or_else(|| self.dense_cell(row, col))
    }

    pub fn can_append_dense_at(&self, row: u32, col: u32) -> bool {
        let sparse_tail = self
            .rows
            .iter()
            .rev()
            .find_map(|(&row, data)| data.cells.keys().next_back().map(|&col| (row, col)));
        self.dense_tail()
            .into_iter()
            .chain(sparse_tail)
            .max()
            .is_none_or(|tail| (row, col) > tail)
    }

    pub fn has_dense_rows(&self) -> bool {
        !self.dense_rows.is_empty()
    }

    pub(crate) fn visit_cells_row_major<E>(
        &self,
        mut visit: impl FnMut(u32, u32, &WriteCell) -> Result<(), E>,
    ) -> Result<(), E> {
        self.visit_logical_rows(|row, sparse, dense| {
            visit_merged_row_cells(sparse, dense, |col, cell| visit(row, col, cell))
        })
    }

    pub(crate) fn visit_logical_rows<E>(
        &self,
        mut visit: impl FnMut(u32, Option<&Row>, &[DenseRow]) -> Result<(), E>,
    ) -> Result<(), E> {
        let mut dense_index = 0;
        let mut sparse = self.rows.iter().peekable();
        while dense_index < self.dense_rows.len() || sparse.peek().is_some() {
            let dense_row = self.dense_rows.get(dense_index).map(|dense| dense.row);
            let sparse_row = sparse.peek().map(|(row, _)| **row);
            let row = match (dense_row, sparse_row) {
                (Some(dense), Some(sparse)) => dense.min(sparse),
                (Some(dense), None) => dense,
                (None, Some(sparse)) => sparse,
                (None, None) => unreachable!(),
            };
            let dense_start = dense_index;
            while self
                .dense_rows
                .get(dense_index)
                .is_some_and(|dense| dense.row == row)
            {
                dense_index += 1;
            }
            let sparse_row = if sparse.peek().is_some_and(|(key, _)| **key == row) {
                sparse.next().map(|(_, value)| value)
            } else {
                None
            };
            visit(row, sparse_row, &self.dense_rows[dense_start..dense_index])?;
        }
        Ok(())
    }

    pub fn set_row_height(&mut self, row: u32, height: f64) {
        self.rows.entry(row).or_default().custom_height = Some(height);
    }

    pub fn set_column(&mut self, col: u32, column: Column) {
        self.columns.insert(col, column);
    }

    pub fn merge(&mut self, range: Merge) {
        self.merges.push(range);
    }

    /// Add a merge by A1 range string (e.g. `"A1:B2"`).
    ///
    /// Returns `Err` when the range fails A1 parsing — the pyclass surfaces
    /// this to Python as `ValueError`.
    pub fn merge_cells(&mut self, range: &str) -> Result<(), String> {
        let ((r1, c1), (r2, c2)) =
            refs::parse_range(range).ok_or_else(|| format!("invalid A1 range: {range:?}"))?;
        self.merges.push(Merge {
            top_row: r1,
            left_col: c1,
            bottom_row: r2,
            right_col: c2,
        });
        Ok(())
    }

    /// Remove a pending merge by A1 range string.
    pub fn unmerge_cells(&mut self, range: &str) -> Result<(), String> {
        let ((r1, c1), (r2, c2)) =
            refs::parse_range(range).ok_or_else(|| format!("invalid A1 range: {range:?}"))?;
        self.merges.retain(|merge| {
            !(merge.top_row == r1
                && merge.left_col == c1
                && merge.bottom_row == r2
                && merge.right_col == c2)
        });
        Ok(())
    }

    /// Set or replace the freeze-pane configuration.
    ///
    /// `freeze_row` and `freeze_col` are 1-based; `0` means no freeze on that
    /// axis. `top_left` is the cell scrolled into the bottom-right pane;
    /// `None` lets the emitter default it.
    pub fn set_freeze(&mut self, freeze_row: u32, freeze_col: u32, top_left: Option<(u32, u32)>) {
        self.freeze = Some(FreezePane {
            freeze_row,
            freeze_col,
            top_left,
        });
        self.split = None;
    }

    /// Set or replace the split-pane configuration. Mutually exclusive with
    /// [`Worksheet::set_freeze`] — calling one clears the other.
    pub fn set_split(&mut self, x_split: f64, y_split: f64, top_left: Option<(u32, u32)>) {
        self.split = Some(SplitPane {
            x_split,
            y_split,
            top_left,
        });
        self.freeze = None;
    }

    /// Set a column's width (in Excel "max-digit-width" units). Other column
    /// metadata (hidden, style_id, outline_level) is preserved if already set.
    pub fn set_column_width(&mut self, col: u32, width: f64) {
        self.columns.entry(col).or_default().width = Some(width);
    }

    /// Set a cell by raw value + optional style id. Convenience wrapper over
    /// [`Worksheet::set_cell`] that the pyclass uses on every Python-side
    /// `write_cell_value` call without having to construct `WriteCell`.
    pub fn write_cell(&mut self, row: u32, col: u32, value: WriteCellValue, style_id: Option<u32>) {
        let cell = WriteCell { value, style_id };
        self.set_cell(row, col, cell);
    }

    /// Rename this sheet, validating the name per Excel rules.
    ///
    /// Errors when the name is empty, longer than 31 chars, contains any of
    /// `/\?*[]:`, or has leading/trailing `'`. Unlike
    /// [`refs::sanitize_sheet_name`] (which silently strips bad chars), this
    /// is the API path Python users hit — they want to know they passed a
    /// bad name, not have it quietly mutated.
    pub fn rename(&mut self, new_name: String) -> Result<(), String> {
        validate_sheet_name(&new_name)?;
        self.name = new_name;
        Ok(())
    }
}

/// Validate an Excel sheet name. Used by [`Worksheet::rename`] and the
/// pyclass's `add_sheet` path. Returns `Err` with a human-readable message.
pub fn validate_sheet_name(name: &str) -> Result<(), String> {
    if name.is_empty() {
        return Err("sheet name must not be empty".to_string());
    }
    if name.chars().count() > 31 {
        return Err(format!(
            "sheet name {name:?} exceeds Excel's 31-char limit ({})",
            name.chars().count()
        ));
    }
    for bad in ['/', '\\', '?', '*', '[', ']', ':'] {
        if name.contains(bad) {
            return Err(format!(
                "sheet name {name:?} contains forbidden character {bad:?}"
            ));
        }
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Err(format!(
            "sheet name {name:?} must not start or end with an apostrophe"
        ));
    }
    Ok(())
}

/// One row's metadata and its cells.
#[derive(Debug, Clone, Default)]
pub struct Row {
    /// If set, the row is emitted with `ht="…" customHeight="1"`.
    pub custom_height: Option<f64>,

    /// If set, the row is hidden (`hidden="1"`).
    pub hidden: bool,

    /// Optional style_id for whole-row default style.
    pub style_id: Option<u32>,

    /// Sparse cell storage, keyed by 1-based column index.
    pub cells: BTreeMap<u32, WriteCell>,
}

pub(crate) fn visit_merged_row_cells<E>(
    sparse: Option<&Row>,
    dense_rows: &[DenseRow],
    mut visit: impl FnMut(u32, &WriteCell) -> Result<(), E>,
) -> Result<(), E> {
    let mut sparse_cells = sparse
        .into_iter()
        .flat_map(|row| row.cells.iter())
        .peekable();
    for dense in dense_rows {
        for (offset, dense_cell) in dense.cells.iter().enumerate() {
            let col = dense.first_col + offset as u32;
            while sparse_cells
                .peek()
                .is_some_and(|(sparse_col, _)| **sparse_col < col)
            {
                let (&sparse_col, sparse_cell) = sparse_cells
                    .next()
                    .expect("peeked sparse cell remains present");
                visit(sparse_col, sparse_cell)?;
            }
            if sparse_cells
                .peek()
                .is_some_and(|(sparse_col, _)| **sparse_col == col)
            {
                let (&sparse_col, sparse_cell) = sparse_cells
                    .next()
                    .expect("peeked sparse cell remains present");
                visit(sparse_col, sparse_cell)?;
            } else {
                visit(col, dense_cell)?;
            }
        }
    }
    for (&col, cell) in sparse_cells {
        visit(col, cell)?;
    }
    Ok(())
}

/// One column's metadata. Excel stores column widths per-range, but the
/// most common API shape is per-column, so we normalize to that and let
/// the emitter coalesce adjacent identical ranges if desired.
#[derive(Debug, Clone, Default)]
pub struct Column {
    /// Column width in "max-digit-width" units (Excel's oddball measure).
    /// Pass-through whatever the Python caller provides.
    pub width: Option<f64>,
    pub hidden: bool,
    pub style_id: Option<u32>,
    /// Outline-grouping level (used by Data → Group).
    pub outline_level: u8,
}

/// A rectangular range of cells merged into one visual cell.
///
/// `top_row` and `bottom_row` are 1-based; `left_col` and `right_col` are
/// 1-based. For a single cell, all four values are equal — but OOXML
/// allows that and Excel treats it as a no-op.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Merge {
    pub top_row: u32,
    pub left_col: u32,
    pub bottom_row: u32,
    pub right_col: u32,
}

/// Freeze-pane configuration: rows above `freeze_row` and columns left
/// of `freeze_col` stay fixed while the user scrolls.
///
/// Pure split panes (resizable dividers, no freeze) use [`SplitPane`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FreezePane {
    /// 1-based row; 0/1 means no horizontal freeze.
    pub freeze_row: u32,
    /// 1-based column; 0/1 means no vertical freeze.
    pub freeze_col: u32,
    /// The top-left cell shown in the bottom-right pane.
    /// If `None`, defaults to `(freeze_row, freeze_col)`.
    pub top_left: Option<(u32, u32)>,
}

/// Split-pane configuration (draggable dividers, no freeze).
///
/// Values are in "twentieths of a point" per the OOXML spec. This is
/// rare enough that callers usually just use [`FreezePane`] instead.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct SplitPane {
    pub x_split: f64,
    pub y_split: f64,
    pub top_left: Option<(u32, u32)>,
}

/// A hyperlink pointing from a cell (or range) to a target URL or location.
///
/// # Internal vs external targets
///
/// [`Hyperlink::is_internal`] is the source of truth for the routing
/// decision. The emitter at [`crate::emit::sheet_xml`] reads the field
/// directly:
///
/// - `is_internal == false`: emitted as
///   `<hyperlink ref="A1" r:id="rIdN"/>` plus an external-target relationship
///   in `xl/worksheets/_rels/sheetN.xml.rels`. `target` is the URL
///   (`"https://example.com/page#section"`, `"mailto:…"`, `"file://…"`, etc.)
///   and is written verbatim into the relationship's `Target` attribute.
///
/// - `is_internal == true`: emitted as
///   `<hyperlink ref="A1" location="Sheet2!A1"/>` with no relationship.
///   `target` stores the bare location (`"Sheet2!A1"`) — no `#` prefix.
///
/// **Why not sniff a `#` prefix?** Because external URLs may legitimately
/// contain a `#` fragment (e.g. `https://example.com/page#section`). The
/// previous implementation used `target.starts_with('#')` which classified
/// such URLs correctly only because the fragment is mid-string, but any
/// caller passing `"#Sheet2!A1"` with `internal=False` would have been
/// silently misrouted. Making the routing explicit removes that footgun.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Hyperlink {
    /// External URL (when `is_internal == false`) or internal location
    /// (`Sheet2!A1` form when `is_internal == true`). Internal targets are
    /// stored *without* the leading `#` — the emitter writes them straight
    /// into the `location` attribute.
    pub target: String,
    /// Optional external-location/fragment attribute paired with an external
    /// relationship target. Openpyxl preserves this as ``Hyperlink.location``
    /// even when ``target`` points at a URL.
    pub location: Option<String>,
    /// Source-of-truth flag for the internal/external routing. Set by the
    /// pyclass dict-to-Hyperlink converter from the user's `internal` key.
    pub is_internal: bool,
    pub display: Option<String>,
    pub tooltip: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SheetVisibility {
    #[default]
    Visible,
    Hidden,
    /// Very-hidden sheets can only be un-hidden via the Excel VBA editor.
    VeryHidden,
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn merge_cells_valid_range_pushes_struct() {
        let mut s = Worksheet::new("S");
        assert!(s.merge_cells("A1:C3").is_ok());
        assert_eq!(s.merges.len(), 1);
        assert_eq!(
            s.merges[0],
            Merge {
                top_row: 1,
                left_col: 1,
                bottom_row: 3,
                right_col: 3
            }
        );
    }

    #[test]
    fn merge_cells_invalid_range_errors() {
        let mut s = Worksheet::new("S");
        assert!(s.merge_cells("not-a-range").is_err());
        assert!(s.merge_cells("").is_err());
        assert!(s.merges.is_empty());
    }

    #[test]
    fn unmerge_cells_removes_existing_range() {
        let mut s = Worksheet::new("S");
        s.merge_cells("A1:B2").unwrap();
        s.merge_cells("D1:E1").unwrap();

        assert!(s.unmerge_cells("A1:B2").is_ok());

        assert_eq!(
            s.merges,
            vec![Merge {
                top_row: 1,
                left_col: 4,
                bottom_row: 1,
                right_col: 5,
            }]
        );
    }

    #[test]
    fn set_freeze_clears_existing_split() {
        let mut s = Worksheet::new("S");
        s.set_split(100.0, 50.0, None);
        assert!(s.split.is_some());
        s.set_freeze(2, 1, None);
        assert!(s.freeze.is_some());
        assert!(s.split.is_none(), "set_freeze must clear split");
    }

    #[test]
    fn set_split_clears_existing_freeze() {
        let mut s = Worksheet::new("S");
        s.set_freeze(2, 1, None);
        assert!(s.freeze.is_some());
        s.set_split(100.0, 50.0, None);
        assert!(s.split.is_some());
        assert!(s.freeze.is_none(), "set_split must clear freeze");
    }

    #[test]
    fn set_column_width_upserts() {
        let mut s = Worksheet::new("S");
        s.set_column_width(1, 12.5);
        assert_eq!(s.columns[&1].width, Some(12.5));
        // Replacing keeps other column metadata intact.
        s.columns.get_mut(&1).unwrap().hidden = true;
        s.set_column_width(1, 20.0);
        assert_eq!(s.columns[&1].width, Some(20.0));
        assert!(
            s.columns[&1].hidden,
            "hidden flag must survive width update"
        );
    }

    #[test]
    fn write_cell_upserts_and_overwrites() {
        let mut s = Worksheet::new("S");
        s.write_cell(1, 1, WriteCellValue::Number(1.0), None);
        assert_eq!(s.rows[&1].cells[&1].value, WriteCellValue::Number(1.0));
        s.write_cell(1, 1, WriteCellValue::String("hi".to_string()), Some(7));
        assert_eq!(
            s.rows[&1].cells[&1].value,
            WriteCellValue::String("hi".to_string())
        );
        assert_eq!(s.rows[&1].cells[&1].style_id, Some(7));
    }

    #[test]
    fn dense_cells_are_visible_and_sparse_cells_override_them() {
        let mut s = Worksheet::new("S");
        s.append_dense_row(
            2,
            3,
            vec![
                WriteCell::new(WriteCellValue::Number(1.0)),
                WriteCell::new(WriteCellValue::String("dense".into())),
            ],
        )
        .unwrap();

        assert_eq!(s.cell(2, 3).unwrap().value, WriteCellValue::Number(1.0));
        s.set_cell(
            2,
            4,
            WriteCell::new(WriteCellValue::String("overlay".into())),
        );
        assert_eq!(
            s.cell(2, 4).unwrap().value,
            WriteCellValue::String("overlay".into())
        );
    }

    #[test]
    fn dense_rows_require_monotonic_valid_coordinates() {
        let mut s = Worksheet::new("S");
        s.append_dense_row(1, 1, vec![WriteCell::new(WriteCellValue::Number(1.0))])
            .unwrap();
        assert!(s
            .append_dense_row(1, 1, vec![WriteCell::new(WriteCellValue::Number(2.0))])
            .is_err());
        assert!(s
            .append_dense_row(
                refs::MAX_ROW + 1,
                1,
                vec![WriteCell::new(WriteCellValue::Number(2.0))]
            )
            .is_err());
    }

    #[test]
    fn rename_valid_updates_name() {
        let mut s = Worksheet::new("Old");
        assert!(s.rename("New".to_string()).is_ok());
        assert_eq!(s.name, "New");
    }

    #[test]
    fn rename_too_long_errors() {
        let mut s = Worksheet::new("Old");
        let too_long = "x".repeat(32);
        let err = s.rename(too_long).unwrap_err();
        assert!(
            err.contains("31"),
            "msg should mention 31-char limit: {err}"
        );
        assert_eq!(s.name, "Old", "name must not change on Err");
    }

    #[test]
    fn rename_empty_errors() {
        let mut s = Worksheet::new("Old");
        assert!(s.rename(String::new()).is_err());
        assert_eq!(s.name, "Old");
    }

    #[test]
    fn rename_forbidden_chars_each_error() {
        for bad in ['/', '\\', '?', '*', '[', ']', ':'] {
            let mut s = Worksheet::new("Old");
            let name = format!("Bad{bad}Name");
            assert!(
                s.rename(name.clone()).is_err(),
                "rename({name:?}) should error on {bad:?}"
            );
        }
    }

    #[test]
    fn rename_apostrophe_edges_errors() {
        let mut s = Worksheet::new("Old");
        assert!(s.rename("'leading".to_string()).is_err());
        assert!(s.rename("trailing'".to_string()).is_err());
        // Internal apostrophe is fine — Excel allows "O'Brien".
        assert!(s.rename("O'Brien".to_string()).is_ok());
        assert_eq!(s.name, "O'Brien");
    }

    #[test]
    fn validate_sheet_name_accepts_31_char_max() {
        let exactly_31 = "x".repeat(31);
        assert!(validate_sheet_name(&exactly_31).is_ok());
        let thirty_two = "x".repeat(32);
        assert!(validate_sheet_name(&thirty_two).is_err());
    }
}
