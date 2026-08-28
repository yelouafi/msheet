//! Whole-row structural command planning from one immutable before-state.

use std::collections::BTreeMap;

use msheet_next_formula::FormulaStructuralTransformError;
use msheet_next_semantics::{CellAddress, CellCoordinate, DefinedNameId, RowInsertion, SheetId};

use crate::formula::FormulaInterner;
use crate::spill::{SpillClaims, SpillRowInsertionError};
use crate::{CanonicalWorkbook, CellContent, PrepareError};

struct PlannedWorksheetCells {
    sheet_id: SheetId,
    cells: BTreeMap<CellCoordinate, CellContent>,
}

pub(crate) struct InsertRowsPlan {
    worksheets: Vec<PlannedWorksheetCells>,
    defined_names: Vec<(DefinedNameId, CellAddress)>,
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
        let spill_claims = claims.insert_rows(insertion).map_err(map_spill_error)?;
        let defined_names = before
            .defined_names()
            .iter()
            .map(|name| {
                insertion
                    .transform_address(name.target())
                    .map(|target| (name.id(), target))
                    .ok_or(PrepareError::StructuralEditCoordinateOverflow(
                        name.target(),
                    ))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let worksheets = before
            .sheets()
            .iter()
            .map(|sheet| {
                plan_worksheet_cells(before, sheet.id(), insertion, interner).map(|cells| {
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
        for worksheet in self.worksheets {
            let replaced = canonical
                .sheet_mut(worksheet.sheet_id)
                .is_some_and(|sheet| {
                    sheet.replace_cells(worksheet.cells);
                    true
                });
            debug_assert!(replaced, "planned worksheet must remain present");
        }
        for (name_id, target) in self.defined_names {
            let replaced = canonical.defined_name_mut(name_id).is_some_and(|name| {
                name.retarget(target);
                true
            });
            debug_assert!(replaced, "planned defined name must remain present");
        }
        *spill_claims = self.spill_claims;
    }
}

fn plan_worksheet_cells(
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
            let content = transform_content(content, old_address, insertion, interner)?;
            Ok((new_address.coordinate(), content))
        })
        .collect()
}

fn transform_content(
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

const fn map_spill_error(error: SpillRowInsertionError) -> PrepareError {
    match error {
        SpillRowInsertionError::AddressOverflow(address) => {
            PrepareError::StructuralEditCoordinateOverflow(address)
        }
        SpillRowInsertionError::SplitFootprint(anchor) => {
            PrepareError::StructuralEditSplitsSpill { anchor }
        }
    }
}
