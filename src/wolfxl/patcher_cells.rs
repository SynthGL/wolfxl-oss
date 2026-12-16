//! Cell-level save phase preparation for the surgical xlsx patcher.

use std::collections::HashMap;
use std::fs::File;

use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use zip::ZipArchive;

use crate::ooxml_util;

use super::patcher_workbook::minimal_styles_xml;
use super::sheet_patcher::CellPatch;
use super::styles::FormatSpec;
use super::{styles, XlsxPatcher};

type ValuePatches = HashMap<(String, String), CellPatch>;
type FormatPatches = HashMap<(String, String), FormatSpec>;

/// Cell patches for one worksheet part, keyed by sheet part path.
pub(super) type SheetCellPatches = HashMap<String, Vec<CellPatch>>;

/// Resolve every queued cell patch into per-sheet worksheet patches.
///
/// Returns the patched styles XML (when any format was queued) and one batch
/// per cell-patch epoch: the epochs sealed by structural ops in queue order,
/// then the open epoch. All formats share one styles part.
pub(super) fn build_sheet_cell_patches_phase(
    patcher: &XlsxPatcher,
    zip: &mut ZipArchive<File>,
) -> PyResult<(Option<String>, Vec<SheetCellPatches>)> {
    let epochs: Vec<(&ValuePatches, &FormatPatches)> = patcher
        .sealed_cell_epochs
        .iter()
        .map(|epoch| (&epoch.values, &epoch.formats))
        .chain(std::iter::once((
            &patcher.value_patches,
            &patcher.format_patches,
        )))
        .collect();

    let mut styles_xml: Option<String> = None;
    let mut style_assignments: Vec<HashMap<(&str, &str), u32>> = Vec::new();
    for (_, formats) in &epochs {
        let mut assignments = HashMap::new();
        for ((sheet, cell), spec) in formats.iter() {
            let xml = match styles_xml.take() {
                Some(xml) => xml,
                None => ooxml_util::zip_read_to_string_opt(zip, "xl/styles.xml")?
                    .unwrap_or_else(minimal_styles_xml),
            };
            let (updated, xf_idx) = styles::apply_format_spec(&xml, spec);
            styles_xml = Some(updated);
            assignments.insert((sheet.as_str(), cell.as_str()), xf_idx);
        }
        style_assignments.push(assignments);
    }

    let mut batches = Vec::with_capacity(epochs.len());
    for ((values, formats), assignments) in epochs.into_iter().zip(&style_assignments) {
        let mut sheet_cell_patches: SheetCellPatches = HashMap::new();

        for ((sheet, cell), patch) in values {
            let Some(sheet_path) = patcher.sheet_paths.get(sheet) else {
                continue;
            };
            let mut patch = patch.clone();
            if let Some(&xf_idx) = assignments.get(&(sheet.as_str(), cell.as_str())) {
                patch.style_index = Some(xf_idx);
            }
            sheet_cell_patches
                .entry(sheet_path.clone())
                .or_default()
                .push(patch);
        }

        for (sheet, cell) in formats.keys() {
            if values.contains_key(&(sheet.clone(), cell.clone())) {
                continue;
            }
            let Some(sheet_path) = patcher.sheet_paths.get(sheet) else {
                continue;
            };
            let xf_idx = assignments[&(sheet.as_str(), cell.as_str())];
            let (row, col) = crate::util::a1_to_row_col(cell).map_err(PyValueError::new_err)?;
            sheet_cell_patches
                .entry(sheet_path.clone())
                .or_default()
                .push(CellPatch {
                    row: row + 1,
                    col: col + 1,
                    value: None,
                    style_index: Some(xf_idx),
                });
        }
        batches.push(sheet_cell_patches);
    }

    Ok((styles_xml, batches))
}
