//! Structural command planning from one immutable before-state.

use std::collections::BTreeMap;

use msheet_next_formula::FormulaStructuralTransformError;
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellsDownInsertion, ColumnDeletion, ColumnInsertion,
    DefinedNameId, RowDeletion, RowInsertion, SheetId,
};

use crate::formula::FormulaInterner;
use crate::spill::{
    SpillCellsDownInsertionError, SpillClaims, SpillColumnDeletionError, SpillColumnInsertionError,
    SpillRowDeletionError, SpillRowInsertionError,
};
use crate::{CanonicalWorkbook, CellContent, DefinedNameTarget, PrepareError, Worksheet};

struct PlannedWorksheetCells {
    sheet_id: SheetId,
    cells: BTreeMap<CellCoordinate, CellContent>,
}

pub(crate) struct InsertRowsPlan {
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, DefinedNameTarget)>,
    spill_claims: SpillClaims,
}

pub(crate) struct InsertCellsDownPlan {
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

impl InsertCellsDownPlan {
    pub(crate) fn prepare(
        before: &CanonicalWorkbook,
        insertion: CellsDownInsertion,
        claims: &SpillClaims,
        interner: &mut FormulaInterner,
    ) -> Result<Self, PrepareError> {
        if before.sheet(insertion.sheet_id()).is_none() {
            return Err(PrepareError::UnknownSheet(insertion.sheet_id()));
        }
        let spill_claims = claims
            .insert_cells_down(insertion)
            .map_err(map_cells_down_insertion_spill_error)?;
        let defined_names = plan_changed_defined_names(before, insertion.sheet_id(), |address| {
            insertion
                .transform_address(address)
                .map(DefinedNameTarget::Cell)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
        })?;
        let worksheets = plan_worksheet_replacements(before, |sheet_id| {
            plan_inserted_cells_down(before, sheet_id, insertion, interner)
        })?;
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
        let defined_names = plan_changed_defined_names(before, insertion.sheet_id(), |address| {
            insertion
                .transform_address(address)
                .map(DefinedNameTarget::Cell)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
        })?;
        let worksheets = plan_worksheet_replacements(before, |sheet_id| {
            plan_inserted_worksheet_cells(before, sheet_id, insertion, interner)
        })?;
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
        let defined_names = plan_changed_defined_names(before, insertion.sheet_id(), |address| {
            insertion
                .transform_address(address)
                .map(DefinedNameTarget::Cell)
                .ok_or(PrepareError::StructuralEditCoordinateOverflow(address))
        })?;
        let worksheets = plan_worksheet_replacements(before, |sheet_id| {
            plan_inserted_column_cells(before, sheet_id, insertion, interner)
        })?;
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
        let defined_names = plan_changed_defined_names(before, deletion.sheet_id(), |address| {
            Ok(deletion
                .transform_address(address)
                .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell))
        })?;
        let worksheets = plan_worksheet_replacements(before, |sheet_id| {
            plan_deleted_column_cells(before, sheet_id, deletion, interner)
        })?;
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
        let defined_names = plan_changed_defined_names(before, deletion.sheet_id(), |address| {
            Ok(deletion
                .transform_address(address)
                .map_or(DefinedNameTarget::DeletedCell, DefinedNameTarget::Cell))
        })?;
        let worksheets = plan_worksheet_replacements(before, |sheet_id| {
            plan_deleted_worksheet_cells(before, sheet_id, deletion, interner)
        })?;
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

fn plan_changed_defined_names(
    before: &CanonicalWorkbook,
    edited_sheet_id: SheetId,
    mut transform: impl FnMut(CellAddress) -> Result<DefinedNameTarget, PrepareError>,
) -> Result<Vec<(DefinedNameId, DefinedNameTarget)>, PrepareError> {
    let mut replacements = Vec::new();
    for name in before.defined_names() {
        let DefinedNameTarget::Cell(address) = name.target() else {
            continue;
        };
        if address.sheet_id() != edited_sheet_id {
            continue;
        }
        let target = transform(address)?;
        if target != name.target() {
            replacements.push((name.id(), target));
        }
    }
    Ok(replacements)
}

fn plan_worksheet_replacements(
    before: &CanonicalWorkbook,
    mut plan: impl FnMut(SheetId) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError>,
) -> Result<Vec<PlannedWorksheetCells>, PrepareError> {
    let mut replacements = Vec::new();
    for sheet in before.sheets() {
        if let Some(cells) = plan(sheet.id())? {
            replacements.push(PlannedWorksheetCells {
                sheet_id: sheet.id(),
                cells,
            });
        }
    }
    Ok(replacements)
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
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    if sheet_id != insertion.sheet_id() {
        return plan_formula_rewrites(sheet, |content, address| {
            transform_content_for_insertion(content, address, insertion, interner).map(Some)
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
                transform_content_for_insertion(content, old_address, insertion, interner)?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn plan_inserted_cells_down(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    insertion: CellsDownInsertion,
    interner: &mut FormulaInterner,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    if sheet_id != insertion.sheet_id() {
        return plan_formula_rewrites(sheet, |content, address| {
            transform_content_for_cells_down_insertion(content, address, insertion, interner)
                .map(Some)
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
            let content = transform_content_for_cells_down_insertion(
                content,
                old_address,
                insertion,
                interner,
            )?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn plan_inserted_column_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    insertion: ColumnInsertion,
    interner: &mut FormulaInterner,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    if sheet_id != insertion.sheet_id() {
        return plan_formula_rewrites(sheet, |content, address| {
            transform_content_for_column_insertion(content, address, insertion, interner).map(Some)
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
                transform_content_for_column_insertion(content, old_address, insertion, interner)?;
            Ok((new_address.coordinate(), content))
        })
        .collect::<Result<_, _>>()?;
    Ok(replacement_if_changed(sheet, cells))
}

fn plan_deleted_column_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    deletion: ColumnDeletion,
    interner: &mut FormulaInterner,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    if sheet_id != deletion.sheet_id() {
        return plan_formula_rewrites(sheet, |content, address| {
            transform_content_for_column_deletion(content, address, deletion, interner)
        });
    }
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
    Ok(replacement_if_changed(sheet, cells))
}

fn plan_deleted_worksheet_cells(
    before: &CanonicalWorkbook,
    sheet_id: SheetId,
    deletion: RowDeletion,
    interner: &mut FormulaInterner,
) -> Result<Option<BTreeMap<CellCoordinate, CellContent>>, PrepareError> {
    let sheet = before
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    if sheet_id != deletion.sheet_id() {
        return plan_formula_rewrites(sheet, |content, address| {
            transform_content_for_deletion(content, address, deletion, interner)
        });
    }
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
    Ok(replacement_if_changed(sheet, cells))
}

fn replacement_if_changed(
    sheet: &Worksheet,
    cells: BTreeMap<CellCoordinate, CellContent>,
) -> Option<BTreeMap<CellCoordinate, CellContent>> {
    (sheet.cells() != &cells).then_some(cells)
}

fn plan_formula_rewrites(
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

fn transform_content_for_cells_down_insertion(
    content: &CellContent,
    old_address: CellAddress,
    insertion: CellsDownInsertion,
    interner: &mut FormulaInterner,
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
