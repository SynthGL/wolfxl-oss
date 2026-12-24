//! Cell-level save phase preparation for the surgical xlsx patcher.

use std::collections::{BTreeSet, HashMap};
use std::fs::File;

use pyo3::exceptions::{PyIOError, PyValueError};
use pyo3::prelude::*;
use zip::ZipArchive;

use crate::ooxml_util;

use super::patcher_workbook::minimal_styles_xml;
use super::sheet_patcher::{cell_styles, patch_worksheet, CellPatch};
use super::styles::FormatSpec;
use super::{styles, XlsxPatcher};

type ValuePatches = HashMap<(String, String), CellPatch>;
type FormatPatches = HashMap<(String, String), FormatSpec>;

/// One queued cell edit: a value patch, a format edit, or both.
pub(super) struct CellEdit {
    patch: CellPatch,
    format: Option<FormatSpec>,
}

/// Cell edits for one epoch, keyed by sheet part path.
pub(super) type SheetCellEdits = HashMap<String, Vec<CellEdit>>;

/// Group every queued cell edit by worksheet part.
///
/// Returns one batch per cell-patch epoch: the epochs sealed by structural ops
/// in queue order, then the open epoch.
pub(super) fn build_sheet_cell_edits_phase(patcher: &XlsxPatcher) -> PyResult<Vec<SheetCellEdits>> {
    let epochs = patcher
        .sealed_cell_epochs
        .iter()
        .map(|epoch| (&epoch.values, &epoch.formats))
        .chain(std::iter::once((
            &patcher.value_patches,
            &patcher.format_patches,
        )));
    epochs
        .map(|(values, formats)| epoch_cell_edits(patcher, values, formats))
        .collect()
}

fn epoch_cell_edits(
    patcher: &XlsxPatcher,
    values: &ValuePatches,
    formats: &FormatPatches,
) -> PyResult<SheetCellEdits> {
    let mut edits: SheetCellEdits = HashMap::new();
    for (key, patch) in values {
        let Some(sheet_path) = patcher.sheet_paths.get(&key.0) else {
            continue;
        };
        edits.entry(sheet_path.clone()).or_default().push(CellEdit {
            patch: patch.clone(),
            format: formats.get(key).cloned(),
        });
    }
    for (key, format) in formats {
        if values.contains_key(key) {
            continue;
        }
        let Some(sheet_path) = patcher.sheet_paths.get(&key.0) else {
            continue;
        };
        let (row, col) = crate::util::a1_to_row_col(&key.1).map_err(PyValueError::new_err)?;
        edits.entry(sheet_path.clone()).or_default().push(CellEdit {
            patch: CellPatch {
                row: row + 1,
                col: col + 1,
                value: None,
                style_index: None,
            },
            format: Some(format.clone()),
        });
    }
    Ok(edits)
}

fn load_styles_xml(zip: &mut ZipArchive<File>) -> PyResult<String> {
    let path = super::patcher_workbook::stylesheet_path(zip)?;
    Ok(ooxml_util::zip_read_to_string_opt(zip, &path)?.unwrap_or_else(minimal_styles_xml))
}

/// Add the queued named styles to the stylesheet, so that cell formats can
/// refer to them by name. Returns `None` when there are none.
pub(super) fn apply_named_styles_phase(
    patcher: &XlsxPatcher,
    zip: &mut ZipArchive<File>,
) -> PyResult<Option<String>> {
    if patcher.queued_named_styles.is_empty() {
        return Ok(None);
    }
    let mut xml = load_styles_xml(zip)?;
    for style in &patcher.queued_named_styles {
        xml = styles::add_named_style(&xml, style)
            .map_err(|e| PyIOError::new_err(format!("Patch failed: {e}")))?;
    }
    Ok(Some(xml))
}

/// Write one batch of cell edits into a worksheet part.
///
/// A format edit starts from the style the cell has in `sheet_xml`, so the
/// parts of the style it does not name are kept. Cells with the same starting
/// style and the same edit share one new style. New styles are appended to
/// `styles_xml`, which is loaded from the source package on first use.
pub(super) fn apply_cell_edits(
    sheet_xml: &str,
    mut edits: Vec<CellEdit>,
    styles_xml: &mut Option<String>,
    zip: &mut ZipArchive<File>,
) -> PyResult<String> {
    let patch_error = |e: String| PyIOError::new_err(format!("Patch failed: {e}"));
    edits.sort_unstable_by_key(|edit| (edit.patch.row, edit.patch.col));

    let formatted: BTreeSet<(u32, u32)> = edits
        .iter()
        .filter(|edit| edit.format.is_some())
        .map(|edit| (edit.patch.row, edit.patch.col))
        .collect();
    let mut patches = Vec::with_capacity(edits.len());
    if formatted.is_empty() {
        patches.extend(edits.into_iter().map(|edit| edit.patch));
    } else {
        let mut xml = match styles_xml.take() {
            Some(xml) => xml,
            None => load_styles_xml(zip)?,
        };
        let bases = cell_styles(sheet_xml, &formatted).map_err(patch_error)?;
        // An index past the end means the default style. It must not pick up a
        // style appended below.
        let existing = styles::cell_xf_count(&xml);
        let mut targets: HashMap<(u32, FormatSpec), u32> = HashMap::new();
        for CellEdit { mut patch, format } in edits {
            if let Some(spec) = format {
                let base = bases[&(patch.row, patch.col)];
                // A replaced style does not depend on the cell's own.
                let keep_base = base < existing && !spec.replace;
                let key = (if keep_base { base } else { u32::MAX }, spec);
                let target = match targets.get(&key) {
                    Some(&target) => target,
                    None => {
                        let (updated, target) =
                            styles::apply_format_spec(&xml, &key.1, key.0).map_err(patch_error)?;
                        xml = updated;
                        targets.insert(key, target);
                        target
                    }
                };
                patch.style_index = Some(target);
            }
            patches.push(patch);
        }
        *styles_xml = Some(xml);
    }
    patch_worksheet(sheet_xml, &patches).map_err(patch_error)
}
