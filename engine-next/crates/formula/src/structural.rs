//! Formula-reference transformation for implemented structural edits.

use std::convert::Infallible;
use std::fmt;

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellsDownInsertion, CellsLeftDeletion, CellsRightInsertion,
    CellsUpDeletion, ColumnDeletion, ColumnInsertion, DefinedNameId, RangeMove, RowDeletion,
    RowInsertion, SheetId,
};

use crate::{
    AxisReference, FormulaAst, FormulaCellReference, FormulaLookupName, FormulaNameReference,
    FormulaNameScope, FormulaReference, FormulaSheetReference,
};

/// Failure to transform durable formula references through a structural edit.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaStructuralTransformError {
    /// A formula address or referenced target would leave the coordinate domain.
    CoordinateOverflow,
    /// A transformed relative reference cannot be represented by its `i32` offset.
    RelativeOffsetOverflow,
}

impl fmt::Display for FormulaStructuralTransformError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "formula structural transform failed: {self:?}")
    }
}

impl std::error::Error for FormulaStructuralTransformError {}

impl FormulaAst<FormulaReference> {
    /// Transforms this formula's direct-cell references through a bounded
    /// downward cell insertion.
    ///
    /// The containing formula address and every valid referenced target are
    /// projected independently from the same before-edit coordinate space.
    /// Absolute axes retain absolute mode and relative axes are re-encoded from
    /// the transformed formula address. An already-invalid relative target
    /// becomes durably invalid when the edit relocates the formula.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a mapped address leaves
    /// the coordinate domain or a relative offset cannot be represented.
    pub fn insert_cells_down(
        &self,
        formula_address: CellAddress,
        insertion: CellsDownInsertion,
    ) -> Result<Self, FormulaStructuralTransformError> {
        let transformed_formula_address = insertion
            .transform_address(formula_address)
            .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_cells_down_insertion(
                reference,
                formula_address,
                transformed_formula_address,
                insertion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
    }

    /// Transforms this formula's direct-cell references through a bounded
    /// rightward cell insertion.
    ///
    /// The containing formula address and every valid referenced target are
    /// projected independently from the same before-edit coordinate space.
    /// Absolute axes retain absolute mode and relative axes are re-encoded from
    /// the transformed formula address. An already-invalid relative target
    /// becomes durably invalid when the edit relocates the formula.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a mapped address leaves
    /// the coordinate domain or a relative offset cannot be represented.
    pub fn insert_cells_right(
        &self,
        formula_address: CellAddress,
        insertion: CellsRightInsertion,
    ) -> Result<Self, FormulaStructuralTransformError> {
        let transformed_formula_address = insertion
            .transform_address(formula_address)
            .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_cells_right_insertion(
                reference,
                formula_address,
                transformed_formula_address,
                insertion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
    }

    /// Transforms this formula and its direct-cell references through a bounded
    /// upward cell deletion.
    ///
    /// A deleted containing address removes the formula and returns `None`. A
    /// surviving reference whose resolved target is deleted becomes a durable
    /// `DeletedCell` marker. Existing markers remain unchanged and can never
    /// rebind.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a transformed relative
    /// reference cannot be represented.
    pub fn delete_cells_up(
        &self,
        formula_address: CellAddress,
        deletion: CellsUpDeletion,
    ) -> Result<Option<Self>, FormulaStructuralTransformError> {
        let Some(transformed_formula_address) = deletion.transform_address(formula_address) else {
            return Ok(None);
        };
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_cells_up_deletion(
                reference,
                formula_address,
                transformed_formula_address,
                deletion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
            .map(Some)
    }

    /// Transforms this formula and its direct-cell references through a bounded
    /// leftward cell deletion.
    ///
    /// A deleted containing address removes the formula and returns `None`. A
    /// surviving reference whose resolved target is deleted becomes a durable
    /// `DeletedCell` marker. Existing markers remain unchanged and can never
    /// rebind.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a transformed relative
    /// reference cannot be represented.
    pub fn delete_cells_left(
        &self,
        formula_address: CellAddress,
        deletion: CellsLeftDeletion,
    ) -> Result<Option<Self>, FormulaStructuralTransformError> {
        let Some(transformed_formula_address) = deletion.transform_address(formula_address) else {
            return Ok(None);
        };
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_cells_left_deletion(
                reference,
                formula_address,
                transformed_formula_address,
                deletion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
            .map(Some)
    }

    /// Transforms this formula through one rectangular range move.
    ///
    /// Formula placement and every valid direct-cell target project
    /// independently. A source target follows the moved range, a
    /// destination-only target becomes a durable deleted-cell marker, and every
    /// other target remains fixed. Cross-sheet placement qualifies cell
    /// references when necessary and freezes contextual defined-name lookup to
    /// the old placement's binding.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a transformed relative
    /// reference cannot be represented.
    pub fn move_range(
        &self,
        formula_address: CellAddress,
        movement: RangeMove,
        resolve_contextual_name: &mut impl FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
    ) -> Result<Self, FormulaStructuralTransformError> {
        let transformed_formula_address = movement.transform_address(formula_address);
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_range_move(
                reference,
                formula_address,
                transformed_formula_address,
                movement,
                resolve_contextual_name,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
    }

    /// Copies this formula while optionally renaming contextual defined-name
    /// lookups selected by the range-copy command.
    ///
    /// Cell references and formula-local occurrence identities remain encoded
    /// unchanged. Relative axes therefore rebase naturally when the copied
    /// formula is evaluated from its new placement, while absolute axes and
    /// explicit sheet or defined-name identities retain their meaning.
    #[must_use]
    pub fn copy_range(
        &self,
        rename_contextual_name: &mut impl FnMut(&FormulaLookupName) -> Option<FormulaLookupName>,
    ) -> Self {
        let mut copy_reference = |_, reference: &FormulaReference| {
            let copied = match reference {
                FormulaReference::Name(FormulaNameReference::Contextual(name)) => {
                    rename_contextual_name(name).map_or_else(
                        || reference.clone(),
                        |renamed| FormulaReference::Name(FormulaNameReference::Contextual(renamed)),
                    )
                }
                FormulaReference::Cell(_)
                | FormulaReference::InvalidCell
                | FormulaReference::DeletedCell
                | FormulaReference::Name(_) => reference.clone(),
            };
            Ok::<_, Infallible>(copied)
        };
        let mut retain_function = |_, _| Ok::<_, Infallible>(());
        match self.try_map_targets(&mut copy_reference, &mut retain_function) {
            Ok(copied) => copied,
            Err(error) => match error {},
        }
    }

    /// Transforms this formula and its direct-cell references through a
    /// whole-column deletion.
    ///
    /// A deleted containing address removes the formula and returns `None`. A
    /// surviving reference whose resolved target is deleted becomes a durable
    /// `DeletedCell` marker. Existing markers remain unchanged and can never
    /// rebind.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a transformed relative
    /// reference cannot be represented.
    pub fn delete_columns(
        &self,
        formula_address: CellAddress,
        deletion: ColumnDeletion,
    ) -> Result<Option<Self>, FormulaStructuralTransformError> {
        let Some(transformed_formula_address) = deletion.transform_address(formula_address) else {
            return Ok(None);
        };
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_column_deletion(
                reference,
                formula_address,
                transformed_formula_address,
                deletion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
            .map(Some)
    }

    /// Transforms this formula's direct-cell references through a whole-column insertion.
    ///
    /// The containing formula address and every valid referenced target are
    /// projected independently from the same before-edit coordinate space.
    /// Absolute axes retain absolute mode and relative axes are re-encoded from
    /// the transformed formula address. An already-invalid relative target
    /// becomes durably invalid when the edit relocates the formula.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a mapped address leaves
    /// the coordinate domain or a relative offset cannot be represented.
    pub fn insert_columns(
        &self,
        formula_address: CellAddress,
        insertion: ColumnInsertion,
    ) -> Result<Self, FormulaStructuralTransformError> {
        let transformed_formula_address = insertion
            .transform_address(formula_address)
            .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_column_insertion(
                reference,
                formula_address,
                transformed_formula_address,
                insertion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
    }

    /// Transforms this formula's direct-cell references through a whole-row insertion.
    ///
    /// The containing formula address and every valid referenced target are
    /// projected independently from the same before-edit coordinate space.
    /// Absolute axes retain absolute mode and relative axes are re-encoded from
    /// the transformed formula address. An already-invalid relative target
    /// becomes durably invalid when the edit relocates the formula.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a mapped address leaves
    /// the coordinate domain or a relative offset cannot be represented.
    pub fn insert_rows(
        &self,
        formula_address: CellAddress,
        insertion: RowInsertion,
    ) -> Result<Self, FormulaStructuralTransformError> {
        let transformed_formula_address = insertion
            .transform_address(formula_address)
            .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_row_insertion(
                reference,
                formula_address,
                transformed_formula_address,
                insertion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
    }

    /// Transforms this formula and its direct-cell references through a
    /// whole-row deletion.
    ///
    /// A deleted containing address removes the formula and returns `None`. A
    /// surviving reference whose resolved target is deleted becomes a durable
    /// `DeletedCell` marker. Existing markers remain unchanged and can never
    /// rebind.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaStructuralTransformError`] when a transformed relative
    /// reference cannot be represented.
    pub fn delete_rows(
        &self,
        formula_address: CellAddress,
        deletion: RowDeletion,
    ) -> Result<Option<Self>, FormulaStructuralTransformError> {
        let Some(transformed_formula_address) = deletion.transform_address(formula_address) else {
            return Ok(None);
        };
        let mut transform_reference = |_, reference: &FormulaReference| {
            transform_reference_for_row_deletion(
                reference,
                formula_address,
                transformed_formula_address,
                deletion,
            )
        };
        let mut retain_function = |_, _| Ok(());
        self.try_map_targets(&mut transform_reference, &mut retain_function)
            .map(Some)
    }
}

fn transform_reference_for_cells_down_insertion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: CellsDownInsertion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let transformed_target = insertion
        .transform_address(target)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_cells_right_insertion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: CellsRightInsertion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let transformed_target = insertion
        .transform_address(target)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_cells_up_deletion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    deletion: CellsUpDeletion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let Some(transformed_target) = deletion.transform_address(target) else {
        return Ok(FormulaReference::DeletedCell);
    };
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_cells_left_deletion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    deletion: CellsLeftDeletion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let Some(transformed_target) = deletion.transform_address(target) else {
        return Ok(FormulaReference::DeletedCell);
    };
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_range_move(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    movement: RangeMove,
    resolve_contextual_name: &mut impl FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    match reference {
        FormulaReference::Cell(cell) => {
            let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id())
            else {
                return Ok(reference.clone());
            };
            let Some(target_coordinate) =
                resolve_reference_coordinate(formula_address.coordinate(), cell)
            else {
                return Ok(preserve_invalid_cell_after_relocation(
                    reference,
                    formula_address,
                    transformed_formula_address,
                ));
            };
            let Some(transformed_target) = movement
                .transform_target_address(CellAddress::new(target_sheet, target_coordinate))
            else {
                return Ok(FormulaReference::DeletedCell);
            };
            Ok(FormulaReference::Cell(FormulaCellReference::new(
                transform_sheet_for_range_move(
                    cell.sheet(),
                    transformed_formula_address.sheet_id(),
                    transformed_target.sheet_id(),
                ),
                encode_axis(
                    cell.row(),
                    transformed_formula_address.coordinate().row(),
                    transformed_target.coordinate().row(),
                )?,
                encode_axis(
                    cell.column(),
                    transformed_formula_address.coordinate().column(),
                    transformed_target.coordinate().column(),
                )?,
            )))
        }
        FormulaReference::Name(name) => Ok(FormulaReference::Name(transform_name_for_range_move(
            name,
            formula_address,
            transformed_formula_address,
            resolve_contextual_name,
        ))),
        FormulaReference::InvalidCell => Ok(FormulaReference::InvalidCell),
        FormulaReference::DeletedCell => Ok(FormulaReference::DeletedCell),
    }
}

fn transform_sheet_for_range_move(
    original: &FormulaSheetReference,
    transformed_formula_sheet: SheetId,
    transformed_target_sheet: SheetId,
) -> FormulaSheetReference {
    match original {
        FormulaSheetReference::Current if transformed_formula_sheet == transformed_target_sheet => {
            FormulaSheetReference::Current
        }
        FormulaSheetReference::Current | FormulaSheetReference::Sheet(_) => {
            FormulaSheetReference::Sheet(transformed_target_sheet)
        }
        FormulaSheetReference::Broken => FormulaSheetReference::Broken,
    }
}

fn transform_name_for_range_move(
    reference: &FormulaNameReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    resolve_contextual_name: &mut impl FnMut(SheetId, &FormulaLookupName) -> Option<DefinedNameId>,
) -> FormulaNameReference {
    if formula_address.sheet_id() == transformed_formula_address.sheet_id() {
        return reference.clone();
    }
    match reference {
        FormulaNameReference::Contextual(name) => {
            resolve_contextual_name(formula_address.sheet_id(), name).map_or_else(
                || FormulaNameReference::Unresolved {
                    scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(
                        formula_address.sheet_id(),
                    )),
                    name: name.clone(),
                },
                FormulaNameReference::Explicit,
            )
        }
        FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Current),
            name,
        } => FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(
                formula_address.sheet_id(),
            )),
            name: name.clone(),
        },
        FormulaNameReference::Explicit(_) | FormulaNameReference::Unresolved { .. } => {
            reference.clone()
        }
    }
}

fn transform_reference_for_column_deletion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    deletion: ColumnDeletion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let Some(transformed_target) = deletion.transform_address(target) else {
        return Ok(FormulaReference::DeletedCell);
    };
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_column_insertion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: ColumnInsertion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let transformed_target = insertion
        .transform_address(target)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_row_insertion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: RowInsertion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let transformed_target = insertion
        .transform_address(target)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn transform_reference_for_row_deletion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    deletion: RowDeletion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let FormulaReference::Cell(cell) = reference else {
        return Ok(reference.clone());
    };
    let Some(target_sheet) = reference_sheet(cell.sheet(), formula_address.sheet_id()) else {
        return Ok(reference.clone());
    };
    let Some(target_coordinate) = resolve_reference_coordinate(formula_address.coordinate(), cell)
    else {
        return Ok(preserve_invalid_cell_after_relocation(
            reference,
            formula_address,
            transformed_formula_address,
        ));
    };
    let target = CellAddress::new(target_sheet, target_coordinate);
    let Some(transformed_target) = deletion.transform_address(target) else {
        return Ok(FormulaReference::DeletedCell);
    };
    Ok(FormulaReference::Cell(FormulaCellReference::new(
        cell.sheet().clone(),
        encode_axis(
            cell.row(),
            transformed_formula_address.coordinate().row(),
            transformed_target.coordinate().row(),
        )?,
        encode_axis(
            cell.column(),
            transformed_formula_address.coordinate().column(),
            transformed_target.coordinate().column(),
        )?,
    )))
}

fn reference_sheet(reference: &FormulaSheetReference, current: SheetId) -> Option<SheetId> {
    match reference {
        FormulaSheetReference::Current => Some(current),
        FormulaSheetReference::Sheet(sheet_id) => Some(*sheet_id),
        FormulaSheetReference::Broken => None,
    }
}

fn preserve_invalid_cell_after_relocation(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
) -> FormulaReference {
    if formula_address == transformed_formula_address {
        reference.clone()
    } else {
        FormulaReference::InvalidCell
    }
}

fn resolve_reference_coordinate(
    anchor: CellCoordinate,
    reference: &FormulaCellReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), reference.row())?,
        resolve_axis(anchor.column(), reference.column())?,
    ))
}

fn resolve_axis(anchor: u32, reference: AxisReference) -> Option<u32> {
    match reference {
        AxisReference::Absolute(index) => Some(index),
        AxisReference::Relative(offset) => {
            u32::try_from(i64::from(anchor) + i64::from(offset)).ok()
        }
    }
}

fn encode_axis(
    original: AxisReference,
    transformed_anchor: u32,
    transformed_target: u32,
) -> Result<AxisReference, FormulaStructuralTransformError> {
    match original {
        AxisReference::Absolute(_) => Ok(AxisReference::Absolute(transformed_target)),
        AxisReference::Relative(_) => {
            let offset = i64::from(transformed_target) - i64::from(transformed_anchor);
            Ok(AxisReference::Relative(i32::try_from(offset).map_err(
                |_| FormulaStructuralTransformError::RelativeOffsetOverflow,
            )?))
        }
    }
}
