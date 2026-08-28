//! Structural command planning from one immutable before-state.

use std::collections::BTreeMap;

use msheet_next_formula::FormulaStructuralTransformError;
use msheet_next_semantics::{
    CellAddress, CellCoordinate, ColumnDeletion, ColumnInsertion, DefinedNameId, RowDeletion,
    RowInsertion, SheetId,
};

use crate::formula::FormulaInterner;
use crate::spill::{
    SpillClaims, SpillColumnDeletionError, SpillColumnInsertionError, SpillRowDeletionError,
    SpillRowInsertionError,
};
use crate::{CanonicalWorkbook, CellContent, DefinedNameTarget, PrepareError};

struct PlannedWorksheetCells {
    sheet_id: SheetId,
    cells: BTreeMap<CellCoordinate, CellContent>,
}

pub(crate) struct InsertRowsPlan {
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, DefinedNameTarget)>,
    spill_claims: SpillClaims,
}

pub(crate) struct InsertColumnsPlan {
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, DefinedNameTarget)>,
    spill_claims: SpillClaims,
}

pub(crate) struct DeleteColumnsPlan {
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, DefinedNameTarget)>,
    spill_claims: SpillClaims,
}

pub(crate) struct DeleteRowsPlan {
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, DefinedNameTarget)>,
    spill_claims: SpillClaims,
}

impl InsertRowsPlan {
    pub(crate) fn prepare(
        before: &CanonicalWorkbook,
        insertion: RowInsertion,
        claims: &SpillClaims,
        interner: &mut FormulaInterner,
    ) -> Result<Self, PrepareError> {
        if before.sheet(insertion.sheet_id()).is_none() {
            return Err(PrepareError::UnknownSheet(insertion.sheet_id()));
        }
        let spill_claims = claims
            .insert_rows(insertion)
            .map_err(map_insertion_spill_error)?;
        let defined_names = before
            .defined_names()
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => insertion
                        .transform_address(address)
                        .map(DefinedNameTarget::Cell)
                        .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))?,
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                Ok((name.id(), target))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let worksheets = before
            .sheets()
            .iter()
            .map(|sheet| {
                plan_inserted_worksheet_cells(before, sheet.id(), insertion, interner).map(
                    |cells| PlannedWorksheetCells {
                        sheet_id: sheet.id(),
                        cells,
                    },
                )
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Self {
            worksheets,
            defined_names,
            spill_claims,
        })
    }

    pub(crate) fn apply(self, canonical: &mut CanonicalWorkbook, spill_claims: &mut SpillClaims) {
        apply_replacements(
            self.worksheets,
            self.defined_names,
            self.spill_claims,
            canonical,
            spill_claims,
        );
    }
}

impl InsertColumnsPlan {
    pub(crate) fn prepare(
        before: &CanonicalWorkbook,
        insertion: ColumnInsertion,
        claims: &SpillClaims,
        interner: &mut FormulaInterner,
    ) -> Result<Self, PrepareError> {
        if before.sheet(insertion.sheet_id()).is_none() {
            return Err(PrepareError::UnknownSheet(insertion.sheet_id()));
        }
        let spill_claims = claims
            .insert_columns(insertion)
            .map_err(map_column_insertion_spill_error)?;
        let defined_names = before
            .defined_names()
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => insertion
                        .transform_address(address)
                        .map(DefinedNameTarget::Cell)
                        .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))?,
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                Ok((name.id(), target))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let worksheets = before
            .sheets()
            .iter()
            .map(|sheet| {
                plan_inserted_column_cells(before, sheet.id(), insertion, interner).map(|cells| {
                    PlannedWorksheetCells {
                        sheet_id: sheet.id(),
                        cells,
                    }
                })
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Self {
            worksheets,
            defined_names,
            spill_claims,
        })
    }

    pub(crate) fn apply(self, canonical: &mut CanonicalWorkbook, spill_claims: &mut SpillClaims) {
        apply_replacements(
            self.worksheets,
            self.defined_names,
            self.spill_claims,
            canonical,
            spill_claims,
        );
    }
}

impl DeleteColumnsPlan {
    pub(crate) fn prepare(
        before: &CanonicalWorkbook,
        deletion: ColumnDeletion,
        claims: &SpillClaims,
        interner: &mut FormulaInterner,
    ) -> Result<Self, PrepareError> {
        if before.sheet(deletion.sheet_id()).is_none() {
            return Err(PrepareError::UnknownSheet(deletion.sheet_id()));
        }
        let spill_claims = claims
            .delete_columns(deletion)
            .map_err(map_column_deletion_spill_error)?;
        let defined_names = before
            .defined_names()
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => deletion
                        .transform_address(address)
                        .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell),
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                (name.id(), target)
            })
            .collect();
        let worksheets = before
            .sheets()
            .iter()
            .map(|sheet| {
                plan_deleted_column_cells(before, sheet.id(), deletion, interner).map(|cells| {
                    PlannedWorksheetCells {
                        sheet_id: sheet.id(),
                        cells,
                    }
                })
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Self {
            worksheets,
            defined_names,
            spill_claims,
        })
    }

    pub(crate) fn apply(self, canonical: &mut CanonicalWorkbook, spill_claims: &mut SpillClaims) {
        apply_replacements(
            self.worksheets,
            self.defined_names,
            self.spill_claims,
            canonical,
            spill_claims,
        );
    }
}

impl DeleteRowsPlan {
    pub(crate) fn prepare(
        before: &CanonicalWorkbook,
        deletion: RowDeletion,
        claims: &SpillClaims,
        interner: &mut FormulaInterner,
    ) -> Result<Self, PrepareError> {
        if before.sheet(deletion.sheet_id()).is_none() {
            return Err(PrepareError::UnknownSheet(deletion.sheet_id()));
        }
        let spill_claims = claims
            .delete_rows(deletion)
            .map_err(map_deletion_spill_error)?;
        let defined_names = before
            .defined_names()
            .iter()
            .map(|name| {
                let target = match name.target() {
                    DefinedNameTarget::Cell(address) => deletion
                        .transform_address(address)
                        .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell),
                    DefinedNameTarget::DeletedCell => DefinedNameTarget::DeletedCell,
                };
                (name.id(), target)
            })
            .collect();
        let worksheets = before
            .sheets()
            .iter()
            .map(|sheet| {
                plan_deleted_worksheet_cells(before, sheet.id(), deletion, interner).map(|cells| {
                    PlannedWorksheetCells {
                        sheet_id: sheet.id(),
                        cells,
                    }
                })
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Self {
            worksheets,
            defined_names,
            spill_claims,
        })
    }

    pub(crate) fn apply(self, canonical: &mut CanonicalWorkbook, spill_claims: &mut SpillClaims) {
        apply_replacements(
            self.worksheets,
            self.defined_names,
            self.spill_claims,
            canonical,
            spill_claims,
        );
    }
}

fn apply_replacements(
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, DefinedNameTarget)>,
    replacement_claims: SpillClaims,
    canonical: &mut CanonicalWorkbook,
    spill_claims: &mut SpillClaims,
) {
    for worksheet in worksheets {
        let replaced = canonical
            .sheet_mut(worksheet.sheet_id)
            .is_some_and(|sheet| {
                sheet.replace_cells(worksheet.cells);
                true
            });
        debug_assert!(replaced, "planned worksheet must remain present");
    }
    for (name_id, target) in defined_names {
        let replaced = canonical.defined_name_mut(name_id).is_some_and(|name| {
            name.retarget(target);
            true
        });
        debug_assert!(replaced, "planned defined name must remain present");
    }
    *spill_claims = replacement_claims;
}

fn plan_inserted_worksheet_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    insertion: RowInsertion,
    interner: &mut FormulaInterner,
) -> Result<BTreeMap<CellCoordinate, CellContent>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    sheet
        .cells()
        .iter()
        .map(|(coordinate, content)| {
            let old_address = CellAddress::new(sheet_id, *coordinate);
            let new_address = insertion
                .transform_address(old_address)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(old_address))?;
            let content =
                transform_content_for_insertion(content, old_address, insertion, interner)?;
            Ok((new_address.coordinate(), content))
        })
        .collect()
}

fn plan_inserted_column_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    insertion: ColumnInsertion,
    interner: &mut FormulaInterner,
) -> Result<BTreeMap<CellCoordinate, CellContent>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    sheet
        .cells()
        .iter()
        .map(|(coordinate, content)| {
            let old_address = CellAddress::new(sheet_id, *coordinate);
            let new_address = insertion
                .transform_address(old_address)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(old_address))?;
            let content =
                transform_content_for_column_insertion(content, old_address, insertion, interner)?;
            Ok((new_address.coordinate(), content))
        })
        .collect()
}

fn plan_deleted_column_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    deletion: ColumnDeletion,
    interner: &mut FormulaInterner,
) -> Result<BTreeMap<CellCoordinate, CellContent>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet_id, *coordinate);
        let Some(new_address) = deletion.transform_address(old_address) else {
            continue;
        };
        let Some(content) =
            transform_content_for_column_deletion(content, old_address, deletion, interner)?
        else {
            continue;
        };
        cells.insert(new_address.coordinate(), content);
    }
    Ok(cells)
}

fn plan_deleted_worksheet_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    deletion: RowDeletion,
    interner: &mut FormulaInterner,
) -> Result<BTreeMap<CellCoordinate, CellContent>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    let mut cells = BTreeMap::new();
    for (coordinate, content) in sheet.cells() {
        let old_address = CellAddress::new(sheet_id, *coordinate);
        let Some(new_address) = deletion.transform_address(old_address) else {
            continue;
        };
        let Some(content) =
            transform_content_for_deletion(content, old_address, deletion, interner)?
        else {
            continue;
        };
        cells.insert(new_address.coordinate(), content);
    }
    Ok(cells)
}

fn transform_content_for_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: RowInsertion,
    interner: &mut FormulaInterner,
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
        formula: interner.intern(transformed),
    })
}

fn transform_content_for_column_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: ColumnInsertion,
    interner: &mut FormulaInterner,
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
        formula: interner.intern(transformed),
    })
}

fn transform_content_for_column_deletion(
    content: &CellContent,
    old_address: CellAddress,
    deletion: ColumnDeletion,
    interner: &mut FormulaInterner,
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
        formula: interner.intern(transformed),
    }))
}

fn transform_content_for_deletion(
    content: &CellContent,
    old_address: CellAddress,
    deletion: RowDeletion,
    interner: &mut FormulaInterner,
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
        formula: interner.intern(transformed),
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
