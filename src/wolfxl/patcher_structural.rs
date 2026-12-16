//! Structural worksheet mutation phases for the surgical xlsx patcher.

use std::collections::{BTreeMap, HashMap};
use std::fs::File;

use pyo3::prelude::*;
use zip::ZipArchive;

use super::patcher_models::StructuralOp;
use super::patcher_sheet_blocks::apply_cell_patches_phase;
use super::patcher_workbook::patched_or_source_part_bytes;
use super::shared_strings;
use super::sheet_patcher::CellPatch;
use super::XlsxPatcher;

fn read_sheet_bytes(
    patcher: &XlsxPatcher,
    file_patches: &HashMap<String, Vec<u8>>,
    zip: &mut ZipArchive<File>,
    sheet_path: &str,
) -> Option<Vec<u8>> {
    if let Some(b) = patched_or_source_part_bytes(file_patches, zip, sheet_path) {
        return Some(b);
    }
    patcher.file_adds.get(sheet_path).cloned()
}

fn store_sheet_bytes(
    patcher: &mut XlsxPatcher,
    file_patches: &mut HashMap<String, Vec<u8>>,
    sheet_path: &str,
    bytes: Vec<u8>,
) {
    if patcher.file_adds.contains_key(sheet_path) {
        patcher.file_adds.insert(sheet_path.to_string(), bytes);
    } else {
        file_patches.insert(sheet_path.to_string(), bytes);
    }
}

fn apply_one_axis_shift(
    patcher: &mut XlsxPatcher,
    file_patches: &mut HashMap<String, Vec<u8>>,
    zip: &mut ZipArchive<File>,
    op: &super::patcher_models::AxisShift,
) -> PyResult<()> {
    let sheet_path = match patcher.sheet_paths.get(&op.sheet) {
        Some(p) => p.clone(),
        None => return Ok(()),
    };

    let axis = match op.axis.as_str() {
        "row" => wolfxl_structural::Axis::Row,
        "col" => wolfxl_structural::Axis::Col,
        _ => return Ok(()),
    };

    let sheet_xml = match read_sheet_bytes(patcher, file_patches, zip, &sheet_path) {
        Some(b) => b,
        None => return Ok(()),
    };
    let wb_xml = {
        let mut b = patched_or_source_part_bytes(file_patches, zip, "xl/workbook.xml");
        if b.is_none() {
            b = patcher.file_adds.get("xl/workbook.xml").cloned();
        }
        b
    };
    let shared_strings_xml = {
        let mut b = patched_or_source_part_bytes(file_patches, zip, "xl/sharedStrings.xml");
        if b.is_none() {
            b = patcher.file_adds.get("xl/sharedStrings.xml").cloned();
        }
        b
    };
    let parsed_shared_strings = shared_strings_xml
        .as_ref()
        .map(|bytes| shared_strings::parse_shared_strings(&String::from_utf8_lossy(bytes)));

    let _ = patcher
        .ancillary
        .populate_for_sheet(zip, &op.sheet, &sheet_path);

    let (comments_part, vml_part, table_paths, drawing_part, ctrl_prop_paths) = {
        let anc = patcher
            .ancillary
            .get(&op.sheet)
            .cloned()
            .unwrap_or_default();
        (
            anc.comments_part,
            anc.vml_drawing_part,
            anc.table_parts.clone(),
            anc.drawing_part,
            anc.ctrl_prop_parts.clone(),
        )
    };

    let mut read_part = |p: &String| -> Option<(String, Vec<u8>)> {
        if let Some(b) = patched_or_source_part_bytes(file_patches, zip, p) {
            return Some((p.clone(), b));
        }
        patcher.file_adds.get(p).cloned().map(|b| (p.clone(), b))
    };
    let comments_bytes = comments_part.as_ref().and_then(&mut read_part);
    let vml_bytes = vml_part.as_ref().and_then(&mut read_part);
    let drawing_bytes = drawing_part.as_ref().and_then(&mut read_part);
    let mut table_bytes: Vec<(String, Vec<u8>)> = Vec::new();
    for tp in &table_paths {
        if let Some(b) = read_part(tp) {
            table_bytes.push(b);
        }
    }
    let mut ctrl_prop_bytes: Vec<(String, Vec<u8>)> = Vec::new();
    for cp in &ctrl_prop_paths {
        if let Some(b) = read_part(cp) {
            ctrl_prop_bytes.push(b);
        }
    }

    let sheet_positions: BTreeMap<String, u32> = patcher
        .sheet_order
        .iter()
        .enumerate()
        .map(|(i, name)| (name.clone(), i as u32))
        .collect();

    let mut inputs = wolfxl_structural::SheetXmlInputs::empty();
    inputs.sheets.insert(op.sheet.clone(), sheet_xml.as_slice());
    inputs
        .sheet_paths
        .insert(op.sheet.clone(), sheet_path.clone());
    if let Some(ref wb) = wb_xml {
        inputs.workbook_xml = Some(wb.as_slice());
    }
    if let Some(ref strings) = parsed_shared_strings {
        inputs.shared_strings = Some(strings.as_slice());
    }
    if !table_bytes.is_empty() {
        let parts: Vec<(String, &[u8])> = table_bytes
            .iter()
            .map(|(p, b)| (p.clone(), b.as_slice()))
            .collect();
        inputs.tables.insert(op.sheet.clone(), parts);
    }
    if let Some((ref p, ref b)) = comments_bytes {
        inputs
            .comments
            .insert(op.sheet.clone(), (p.clone(), b.as_slice()));
    }
    if let Some((ref p, ref b)) = vml_bytes {
        inputs
            .vml
            .insert(op.sheet.clone(), (p.clone(), b.as_slice()));
    }
    if let Some((ref p, ref b)) = drawing_bytes {
        inputs
            .drawings
            .insert(op.sheet.clone(), (p.clone(), b.as_slice()));
    }
    if !ctrl_prop_bytes.is_empty() {
        let parts: Vec<(String, &[u8])> = ctrl_prop_bytes
            .iter()
            .map(|(p, b)| (p.clone(), b.as_slice()))
            .collect();
        inputs.control_props.insert(op.sheet.clone(), parts);
    }
    inputs.sheet_positions = sheet_positions;

    let ops_one = vec![wolfxl_structural::AxisShiftOp {
        sheet: op.sheet.clone(),
        axis,
        idx: op.idx,
        n: op.n,
    }];
    let mutations = wolfxl_structural::apply_workbook_shift(inputs, &ops_one);
    for (path, bytes) in mutations.file_patches {
        if patcher.file_adds.contains_key(&path) {
            patcher.file_adds.insert(path, bytes);
        } else {
            file_patches.insert(path, bytes);
        }
    }

    Ok(())
}

fn apply_one_range_move(
    patcher: &mut XlsxPatcher,
    file_patches: &mut HashMap<String, Vec<u8>>,
    zip: &mut ZipArchive<File>,
    op: &super::patcher_models::RangeMove,
) -> PyResult<()> {
    let sheet_path = match patcher.sheet_paths.get(&op.sheet) {
        Some(p) => p.clone(),
        None => return Ok(()),
    };

    let sheet_xml = match read_sheet_bytes(patcher, file_patches, zip, &sheet_path) {
        Some(b) => b,
        None => return Ok(()),
    };

    let plan = wolfxl_structural::RangeMovePlan {
        src_lo: (op.src_min_row, op.src_min_col),
        src_hi: (op.src_max_row, op.src_max_col),
        d_row: op.d_row,
        d_col: op.d_col,
        translate: op.translate,
    };
    let new_bytes = wolfxl_structural::apply_range_move(&sheet_xml, &plan);
    if new_bytes != sheet_xml {
        store_sheet_bytes(patcher, file_patches, &sheet_path, new_bytes);
    }

    Ok(())
}

/// Apply the queued structural ops in user-call order.
///
/// `later_batches[i]` holds the cell patches queued between op `i` and op
/// `i + 1`; the last entry holds the patches queued after the final op. Each
/// batch is written right before the next op, so it is shifted only by the
/// ops queued after it. Phase 3 already wrote the batch queued before the
/// first op.
pub(super) fn apply_structural_ops_phase(
    patcher: &mut XlsxPatcher,
    later_batches: &[HashMap<String, Vec<CellPatch>>],
    file_patches: &mut HashMap<String, Vec<u8>>,
    zip: &mut ZipArchive<File>,
) -> PyResult<()> {
    let ops = patcher.queued_structural_ops.clone();
    for (i, op) in ops.iter().enumerate() {
        if i > 0 {
            apply_cell_patches_phase(patcher, &later_batches[i - 1], file_patches, zip)?;
        }
        match op {
            StructuralOp::AxisShift(shift) => {
                apply_one_axis_shift(patcher, file_patches, zip, shift)?
            }
            StructuralOp::RangeMove(range_move) => {
                apply_one_range_move(patcher, file_patches, zip, range_move)?
            }
        }
    }
    if let Some(last) = later_batches.last() {
        apply_cell_patches_phase(patcher, last, file_patches, zip)?;
    }

    Ok(())
}
