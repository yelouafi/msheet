//! Structural command execution on one disposable private draft.

use std::collections::{BTreeMap, BTreeSet};

use msheet_next_formula::{FormulaLookupName, FormulaStructuralTransformError};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellsDownInsertion, CellsLeftDeletion, CellsRightInsertion,
    CellsUpDeletion, ColumnDeletion, ColumnInsertion, DefinedNameId, RangeMove, RowDeletion,
    RowInsertion, SheetId,
};

use crate::spill::{
    SpillCellsDownInsertionError, SpillCellsLeftDeletionError, SpillCellsRightInsertionError,
    SpillCellsUpDeletionError, SpillClaims, SpillColumnDeletionError, SpillColumnInsertionError,
    SpillRowDeletionError, SpillRowInsertionError,
};
use crate::{
    CanonicalWorkbook, CellContent, DefinedName, DefinedNameScope, DefinedNameTarget, PrepareError,
    Worksheet,
};

pub(crate) fn insert_cells_down(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    insertion: CellsDownInsertion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, insertion.sheet_id())?;
    let replacement_claims = claims
        .insert_cells_down(insertion)
        .map_err(map_cells_down_insertion_spill_error)?;
    transform_worksheets(canonical, |sheet| inserted_cells_down(sheet, insertion))?;
    transform_defined_names(canonical, insertion.sheet_id(), |address| {
        insertion
            .transform_address(address)
            .map(DefinedNameTarget::Cell)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn insert_cells_right(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    insertion: CellsRightInsertion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, insertion.sheet_id())?;
    let replacement_claims = claims
        .insert_cells_right(insertion)
        .map_err(map_cells_right_insertion_spill_error)?;
    transform_worksheets(canonical, |sheet| inserted_cells_right(sheet, insertion))?;
    transform_defined_names(canonical, insertion.sheet_id(), |address| {
        insertion
            .transform_address(address)
            .map(DefinedNameTarget::Cell)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn delete_cells_up(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    deletion: CellsUpDeletion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, deletion.sheet_id())?;
    let replacement_claims = claims
        .delete_cells_up(deletion)
        .map_err(map_cells_up_deletion_spill_error)?;
    transform_worksheets(canonical, |sheet| deleted_cells_up(sheet, deletion))?;
    transform_defined_names(canonical, deletion.sheet_id(), |address| {
        Ok(deletion
            .transform_address(address)
            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn delete_cells_left(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    deletion: CellsLeftDeletion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, deletion.sheet_id())?;
    let replacement_claims = claims
        .delete_cells_left(deletion)
        .map_err(map_cells_left_deletion_spill_error)?;
    transform_worksheets(canonical, |sheet| deleted_cells_left(sheet, deletion))?;
    transform_defined_names(canonical, deletion.sheet_id(), |address| {
        Ok(deletion
            .transform_address(address)
            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn move_range(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    movement: RangeMove,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, movement.source().sheet_id())?;
    ensure_sheet_exists(canonical, movement.target().sheet_id())?;
    let source_cells = canonical
        .sheet(movement.source().sheet_id())
        .ok_or(PrepareError::UnknownSheet(movement.source().sheet_id()))?
        .cells()
        .clone();
    let moved_canonical_targets = source_cells
        .keys()
        .filter_map(|coordinate| {
            let address = CellAddress::new(movement.source().sheet_id(), *coordinate);
            movement
                .source()
                .contains(address)
                .then(|| movement.transform_address(address))
        })
        .collect::<BTreeSet<_>>();
    let replacement_claims = claims.move_range(movement, &moved_canonical_targets);
    let defined_names = canonical.defined_names().to_vec();
    transform_worksheets(canonical, |sheet| {
        moved_range_cells(sheet, &source_cells, &defined_names, movement)
    })?;
    transform_range_move_defined_names(canonical, movement);
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn insert_rows(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    insertion: RowInsertion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, insertion.sheet_id())?;
    let replacement_claims = claims
        .insert_rows(insertion)
        .map_err(map_insertion_spill_error)?;
    transform_worksheets(canonical, |sheet| inserted_row_cells(sheet, insertion))?;
    transform_defined_names(canonical, insertion.sheet_id(), |address| {
        insertion
            .transform_address(address)
            .map(DefinedNameTarget::Cell)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn insert_columns(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    insertion: ColumnInsertion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, insertion.sheet_id())?;
    let replacement_claims = claims
        .insert_columns(insertion)
        .map_err(map_column_insertion_spill_error)?;
    transform_worksheets(canonical, |sheet| inserted_column_cells(sheet, insertion))?;
    transform_defined_names(canonical, insertion.sheet_id(), |address| {
        insertion
            .transform_address(address)
            .map(DefinedNameTarget::Cell)
            .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn delete_columns(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    deletion: ColumnDeletion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, deletion.sheet_id())?;
    let replacement_claims = claims
        .delete_columns(deletion)
        .map_err(map_column_deletion_spill_error)?;
    transform_worksheets(canonical, |sheet| deleted_column_cells(sheet, deletion))?;
    transform_defined_names(canonical, deletion.sheet_id(), |address| {
        Ok(deletion
            .transform_address(address)
            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell))
    })?;
    *claims = replacement_claims;
    Ok(())
}

pub(crate) fn delete_rows(
    canonical: &mut CanonicalWorkbook,
    claims: &mut SpillClaims,
    deletion: RowDeletion,
) -> Result<(), PrepareError> {
    ensure_sheet_exists(canonical, deletion.sheet_id())?;
    let replacement_claims = claims
        .delete_rows(deletion)
        .map_err(map_deletion_spill_error)?;
    transform_worksheets(canonical, |sheet| deleted_row_cells(sheet, deletion))?;
    transform_defined_names(canonical, deletion.sheet_id(), |address| {
        Ok(deletion
            .transform_address(address)
            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell))
    })?;
    *claims = replacement_claims;
    Ok(())
}

fn ensure_sheet_exists(
    canonical: &CanonicalWorkbook,
    sheet_id: SheetId,
) -> Result<(), PrepareError> {
    canonical
        .sheet(sheet_id)
        .map(|_| ())
        .ok_or(PrepareError::UnknownSheet(sheet_id))
}

fn transform_defined_names(
    canonical: &mut CanonicalWorkbook,
    edited_sheet_id: SheetId,
    mut transform: impl FnMut(CellAddress) -> Result<DefinedNameTarget, PrepareError>,
) -> Result<(), PrepareError> {
    for name in canonical.defined_names_mut() {
        let DefinedNameTarget::Cell(address) = name.target() else {
            continue;
        };
        if address.sheet_id() != edited_sheet_id {
            continue;
        }
        let target = transform(address)?;
        if target != name.target() {
            name.retarget(target);
        }
    }
    Ok(())
}

fn transform_range_move_defined_names(canonical: &mut CanonicalWorkbook, movement: RangeMove) {
    for name in canonical.defined_names_mut() {
        let DefinedNameTarget::Cell(address) = name.target() else {
            continue;
        };
        let target = movement
            .transform_target_address(address)
            .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell);
        if target != name.target() {
            name.retarget(target);
        }
    }
}

fn transform_worksheets(
    canonical: &mut CanonicalWorkbook,
    mut transform: impl FnMut(
        &Worksheet,
    )
        -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError>,
) -> Result<(), PrepareError> {
    for sheet in canonical.sheets_mut() {
        let replacement = transform(sheet)?;
        if let Some(cells) = replacement {
            sheet.replace_cells(cells);
        }
    }
    Ok(())
}

fn inserted_row_cells(
    sheet: &Worksheet,
    insertion: RowInsertion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != insertion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_insertion(content, address, insertion).map(Some)
        });
    }
    let cells = sheet
        .cells()
        .iter()
        .map(|(coordinate, content)| {
            let old_address = CellAddress::new(sheet_id, *coordinate);
            let new_address = insertion
                .transform_address(old_address)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(old_address))?;
            let content = transform_content_for_insertion(content, old_address, insertion)?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn inserted_cells_down(
    sheet: &Worksheet,
    insertion: CellsDownInsertion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != insertion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_cells_down_insertion(content, address, insertion).map(Some)
        });
    }
    let cells = sheet
        .cells()
        .iter()
        .map(|(coordinate, content)| {
            let old_address = CellAddress::new(sheet_id, *coordinate);
            let new_address = insertion
                .transform_address(old_address)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(old_address))?;
            let content =
                transform_content_for_cells_down_insertion(content, old_address, insertion)?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn inserted_cells_right(
    sheet: &Worksheet,
    insertion: CellsRightInsertion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != insertion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_cells_right_insertion(content, address, insertion).map(Some)
        });
    }
    let cells = sheet
        .cells()
        .iter()
        .map(|(coordinate, content)| {
            let old_address = CellAddress::new(sheet_id, *coordinate);
            let new_address = insertion
                .transform_address(old_address)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(old_address))?;
            let content =
                transform_content_for_cells_right_insertion(content, old_address, insertion)?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn deleted_cells_up(
    sheet: &Worksheet,
    deletion: CellsUpDeletion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != deletion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_cells_up_deletion(content, address, deletion)
        });
    }
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet_id, *coordinate);
        let Some(new_address) = deletion.transform_address(old_address) else {
            continue;
        };
        let Some(content) =
            transform_content_for_cells_up_deletion(content, old_address, deletion)?
        else {
            continue;
        };
        cells.insert(new_address.coordinate(), content);
    }
    Ok(replacement_if_changed(sheet, cells))
}

fn deleted_cells_left(
    sheet: &Worksheet,
    deletion: CellsLeftDeletion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != deletion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_cells_left_deletion(content, address, deletion)
        });
    }
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet_id, *coordinate);
        let Some(new_address) = deletion.transform_address(old_address) else {
            continue;
        };
        let Some(content) =
            transform_content_for_cells_left_deletion(content, old_address, deletion)?
        else {
            continue;
        };
        cells.insert(new_address.coordinate(), content);
    }
    Ok(replacement_if_changed(sheet, cells))
}

fn moved_range_cells(
    sheet: &Worksheet,
    source_cells: &BTreeMap<CellCoordinate, CellContent>,
    defined_names: &[DefinedName],
    movement: RangeMove,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet.id(), *coordinate);
        if movement.source().contains(old_address) || movement.target().contains(old_address) {
            continue;
        }
        let content =
            transform_content_for_range_move(content, old_address, defined_names, movement)?;
        cells.insert(*coordinate, content);
    }
    if sheet.id() == movement.target().sheet_id() {
        for (coordinate, content) in source_cells {
            let old_address = CellAddress::new(movement.source().sheet_id(), *coordinate);
            if !movement.source().contains(old_address) {
                continue;
            }
            let new_address = movement.transform_address(old_address);
            let content =
                transform_content_for_range_move(content, old_address, defined_names, movement)?;
            cells.insert(new_address.coordinate(), content);
        }
    }
    Ok(replacement_if_changed(sheet, cells))
}

fn inserted_column_cells(
    sheet: &Worksheet,
    insertion: ColumnInsertion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != insertion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_column_insertion(content, address, insertion).map(Some)
        });
    }
    let cells = sheet
        .cells()
        .iter()
        .map(|(coordinate, content)| {
            let old_address = CellAddress::new(sheet_id, *coordinate);
            let new_address = insertion
                .transform_address(old_address)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(old_address))?;
            let content = transform_content_for_column_insertion(content, old_address, insertion)?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn deleted_column_cells(
    sheet: &Worksheet,
    deletion: ColumnDeletion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != deletion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_column_deletion(content, address, deletion)
        });
    }
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet_id, *coordinate);
        let Some(new_address) = deletion.transform_address(old_address) else {
            continue;
        };
        let Some(content) = transform_content_for_column_deletion(content, old_address, deletion)?
        else {
            continue;
        };
        cells.insert(new_address.coordinate(), content);
    }
    Ok(replacement_if_changed(sheet, cells))
}

fn deleted_row_cells(
    sheet: &Worksheet,
    deletion: RowDeletion,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet_id = sheet.id();
    if sheet_id != deletion.sheet_id() {
        return rewritten_formula_cells(sheet, |content, address| {
            transform_content_for_deletion(content, address, deletion)
        });
    }
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet_id, *coordinate);
        let Some(new_address) = deletion.transform_address(old_address) else {
            continue;
        };
        let Some(content) = transform_content_for_deletion(content, old_address, deletion)? else {
            continue;
        };
        cells.insert(new_address.coordinate(), content);
    }
    Ok(replacement_if_changed(sheet, cells))
}

fn replacement_if_changed(
    sheet: &Worksheet,
    cells: BTreeMap<CellCoordinate, CellContent>,
) -> Option<BTreeMap<CellCoordinate, CellContent>> {
    (sheet.cells() != &cells).then_some(cells)
}

fn rewritten_formula_cells(
    sheet: &Worksheet,
    mut transform: impl FnMut(&CellContent, CellAddress) -> Result<Option<CellContent>, PrepareError>,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let mut updates = Vec::new();
    for (coordinate, content) in sheet.cells() {
        if content.as_formula().is_none() {
            continue;
        }
        let transformed = transform(content, CellAddress::new(sheet.id(), *coordinate))?;
        if transformed.as_ref() != Some(content) {
            updates.push((*coordinate, transformed));
        }
    }
    if updates.is_empty() {
        return Ok(None);
    }
    let mut cells = sheet.cells().clone();
    for (coordinate, content) in updates {
        if let Some(content) = content {
            cells.insert(coordinate, content);
        } else {
            cells.remove(&coordinate);
        }
    }
    Ok(Some(cells))
}

fn transform_content_for_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: RowInsertion,
) -> Result<CellContent, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(content.clone());
    };
    let transformed = formula
        .insert_rows(old_address, insertion)
        .map_err(|error| map_formula_error(old_address, error))?;
    if transformed == *formula {
        return Ok(content.clone());
    }
    Ok(CellContent::Formula {
        formula: transformed,
    })
}

fn transform_content_for_cells_down_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: CellsDownInsertion,
) -> Result<CellContent, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(content.clone());
    };
    let transformed = formula
        .insert_cells_down(old_address, insertion)
        .map_err(|error| map_formula_error(old_address, error))?;
    if transformed == *formula {
        return Ok(content.clone());
    }
    Ok(CellContent::Formula {
        formula: transformed,
    })
}

fn transform_content_for_cells_right_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: CellsRightInsertion,
) -> Result<CellContent, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(content.clone());
    };
    let transformed = formula
        .insert_cells_right(old_address, insertion)
        .map_err(|error| map_formula_error(old_address, error))?;
    if transformed == *formula {
        return Ok(content.clone());
    }
    Ok(CellContent::Formula {
        formula: transformed,
    })
}

fn transform_content_for_cells_up_deletion(
    content: &CellContent,
    old_address: CellAddress,
    deletion: CellsUpDeletion,
) -> Result<Option<CellContent>, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(Some(content.clone()));
    };
    let transformed = formula
        .delete_cells_up(old_address, deletion)
        .map_err(|error| map_formula_error(old_address, error))?;
    let Some(transformed) = transformed else {
        return Ok(None);
    };
    if transformed == *formula {
        return Ok(Some(content.clone()));
    }
    Ok(Some(CellContent::Formula {
        formula: transformed,
    }))
}

fn transform_content_for_cells_left_deletion(
    content: &CellContent,
    old_address: CellAddress,
    deletion: CellsLeftDeletion,
) -> Result<Option<CellContent>, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(Some(content.clone()));
    };
    let transformed = formula
        .delete_cells_left(old_address, deletion)
        .map_err(|error| map_formula_error(old_address, error))?;
    let Some(transformed) = transformed else {
        return Ok(None);
    };
    if transformed == *formula {
        return Ok(Some(content.clone()));
    }
    Ok(Some(CellContent::Formula {
        formula: transformed,
    }))
}

fn transform_content_for_range_move(
    content: &CellContent,
    old_address: CellAddress,
    defined_names: &[DefinedName],
    movement: RangeMove,
) -> Result<CellContent, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(content.clone());
    };
    let mut resolve_contextual_name = |sheet_id, lookup: &FormulaLookupName| {
        resolve_contextual_name(defined_names, sheet_id, lookup)
    };
    let transformed = formula
        .move_range(old_address, movement, &mut resolve_contextual_name)
        .map_err(|error| map_formula_error(old_address, error))?;
    if transformed == *formula {
        return Ok(content.clone());
    }
    Ok(CellContent::Formula {
        formula: transformed,
    })
}

fn resolve_contextual_name(
    defined_names: &[DefinedName],
    sheet_id: SheetId,
    lookup: &FormulaLookupName,
) -> Option<DefinedNameId> {
    defined_names
        .iter()
        .find(|name| {
            name.scope() == DefinedNameScope::Worksheet(sheet_id)
                && name.name().lookup_key() == lookup
        })
        .or_else(|| {
            defined_names.iter().find(|name| {
                name.scope() == DefinedNameScope::Workbook && name.name().lookup_key() == lookup
            })
        })
        .map(DefinedName::id)
}

fn transform_content_for_column_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: ColumnInsertion,
) -> Result<CellContent, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(content.clone());
    };
    let transformed = formula
        .insert_columns(old_address, insertion)
        .map_err(|error| map_formula_error(old_address, error))?;
    if transformed == *formula {
        return Ok(content.clone());
    }
    Ok(CellContent::Formula {
        formula: transformed,
    })
}

fn transform_content_for_column_deletion(
    content: &CellContent,
    old_address: CellAddress,
    deletion: ColumnDeletion,
) -> Result<Option<CellContent>, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(Some(content.clone()));
    };
    let transformed = formula
        .delete_columns(old_address, deletion)
        .map_err(|error| map_formula_error(old_address, error))?;
    let Some(transformed) = transformed else {
        return Ok(None);
    };
    if transformed == *formula {
        return Ok(Some(content.clone()));
    }
    Ok(Some(CellContent::Formula {
        formula: transformed,
    }))
}

fn transform_content_for_deletion(
    content: &CellContent,
    old_address: CellAddress,
    deletion: RowDeletion,
) -> Result<Option<CellContent>, PrepareError> {
    let Some(formula) = content.as_formula() else {
        return Ok(Some(content.clone()));
    };
    let transformed = formula
        .delete_rows(old_address, deletion)
        .map_err(|error| map_formula_error(old_address, error))?;
    let Some(transformed) = transformed else {
        return Ok(None);
    };
    if transformed == *formula {
        return Ok(Some(content.clone()));
    }
    Ok(Some(CellContent::Formula {
        formula: transformed,
    }))
}

const fn map_formula_error(
    formula_address: CellAddress,
    error: FormulaStructuralTransformError,
) -> PrepareError {
    match error {
        FormulaStructuralTransformError::CoordinateOverflow
        | FormulaStructuralTransformError::RelativeOffsetOverflow => {
            PrepareError::StructuralFormulaReferenceOverflow { formula_address }
        }
    }
}

const fn map_insertion_spill_error(error: SpillRowInsertionError) -> PrepareError {
    match error {
        SpillRowInsertionError::AddressOverflow(address) => {
            PrepareError::StructuralEditCoordinateOverflow(address)
        }
        SpillRowInsertionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_cells_down_insertion_spill_error(error: SpillCellsDownInsertionError) -> PrepareError {
    match error {
        SpillCellsDownInsertionError::AddressOverflow(address) => {
            PrepareError::StructuralEditCoordinateOverflow(address)
        }
        SpillCellsDownInsertionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_cells_right_insertion_spill_error(
    error: SpillCellsRightInsertionError,
) -> PrepareError {
    match error {
        SpillCellsRightInsertionError::AddressOverflow(address) => {
            PrepareError::StructuralEditCoordinateOverflow(address)
        }
        SpillCellsRightInsertionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_cells_up_deletion_spill_error(error: SpillCellsUpDeletionError) -> PrepareError {
    match error {
        SpillCellsUpDeletionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_cells_left_deletion_spill_error(error: SpillCellsLeftDeletionError) -> PrepareError {
    match error {
        SpillCellsLeftDeletionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_column_insertion_spill_error(error: SpillColumnInsertionError) -> PrepareError {
    match error {
        SpillColumnInsertionError::AddressOverflow(address) => {
            PrepareError::StructuralEditCoordinateOverflow(address)
        }
        SpillColumnInsertionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_column_deletion_spill_error(error: SpillColumnDeletionError) -> PrepareError {
    match error {
        SpillColumnDeletionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}

const fn map_deletion_spill_error(error: SpillRowDeletionError) -> PrepareError {
    match error {
        SpillRowDeletionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}
