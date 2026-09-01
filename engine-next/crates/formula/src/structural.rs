//! Formula-reference transformation for implemented structural edits.

use std::convert::Infallible;
use std::fmt;

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, DefinedNameId,
    RangeMove, RowDeletion, RowInsertion, SheetId, TableColumnId, TableId,
};

use crate::{
    AxisReference, FormulaArgument, FormulaAst, FormulaCellReference, FormulaLookupName,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeKind, FormulaRangeReference,
    FormulaReference, FormulaSheetReference, FormulaStructuredReference, StructuredReferenceKind,
};

/// Failure to transform durable formula references through a structural edit.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaStructuralTransformError {
    /// A formula address or referenced target would leave the coordinate domain.
    CoordinateOverflow,
    /// A transformed relative reference cannot be represented by its `i32` offset.
    RelativeOffsetOverflow,
    /// A bounded edit would split one rectangular reference into multiple areas.
    NonRectangularRange,
}

impl fmt::Display for FormulaStructuralTransformError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "formula structural transform failed: {self:?}")
    }
}

impl std::error::Error for FormulaStructuralTransformError {}

impl FormulaAst<FormulaReference> {
    /// Freezes references to one table as ordinary positional references.
    ///
    /// Complete columns become explicit absolute ranges. Current-row
    /// references become explicit-sheet cells with an absolute column and a
    /// row-relative zero offset, preserving their per-formula-row meaning after
    /// the table metadata is removed. Formula occurrence identities are
    /// unchanged.
    /// Returns `None` without cloning the formula when it does not reference the
    /// target table.
    #[must_use]
    pub fn freeze_table_references(
        &self,
        table_id: TableId,
        column_ranges: &[(TableColumnId, CellRange)],
    ) -> Option<Self> {
        if !node_references_table(self.root(), table_id) {
            return None;
        }
        let mut freeze_reference = |_, reference: &FormulaReference| {
            let frozen = match reference {
                FormulaReference::Structured(FormulaStructuredReference::Bound {
                    table_id: referenced_table,
                    column_id,
                    kind,
                }) if *referenced_table == table_id => {
                    freeze_structured_reference(*column_id, *kind, column_ranges)
                }
                FormulaReference::Cell(_)
                | FormulaReference::Range(_)
                | FormulaReference::InvalidCell
                | FormulaReference::DeletedCell
                | FormulaReference::InvalidRange
                | FormulaReference::DeletedRange
                | FormulaReference::Name(_)
                | FormulaReference::Structured(_) => reference.clone(),
            };
            Ok::<_, Infallible>(frozen)
        };
        let mut retain_function = |_, _| Ok::<_, Infallible>(());
        Some(
            match self.try_map_targets(&mut freeze_reference, &mut retain_function) {
                Ok(frozen) => frozen,
                Err(error) => match error {},
            },
        )
    }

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
                | FormulaReference::Range(_)
                | FormulaReference::InvalidCell
                | FormulaReference::DeletedCell
                | FormulaReference::InvalidRange
                | FormulaReference::DeletedRange
                | FormulaReference::Name(_)
                | FormulaReference::Structured(_) => reference.clone(),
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

fn node_references_table(root: &FormulaNode<FormulaReference>, table_id: TableId) -> bool {
    let mut pending = vec![root];
    while let Some(node) = pending.pop() {
        match node.kind() {
            FormulaNodeKind::Reference(FormulaReference::Structured(
                FormulaStructuredReference::Bound {
                    table_id: referenced_table,
                    ..
                },
            )) if *referenced_table == table_id => return true,
            FormulaNodeKind::Unary { operand, .. } => pending.push(operand),
            FormulaNodeKind::Binary { left, right, .. } => {
                pending.push(right);
                pending.push(left);
            }
            FormulaNodeKind::Function { arguments, .. } => {
                pending.extend(arguments.iter().filter_map(|argument| match argument {
                    FormulaArgument::Omitted => None,
                    FormulaArgument::Expression(expression) => Some(expression.as_ref()),
                }));
            }
            FormulaNodeKind::Scalar(_)
            | FormulaNodeKind::Reference(
                FormulaReference::Cell(_)
                | FormulaReference::Range(_)
                | FormulaReference::InvalidCell
                | FormulaReference::DeletedCell
                | FormulaReference::InvalidRange
                | FormulaReference::DeletedRange
                | FormulaReference::Name(_)
                | FormulaReference::Structured(_),
            ) => {}
        }
    }
    false
}

fn freeze_structured_reference(
    column_id: TableColumnId,
    kind: StructuredReferenceKind,
    column_ranges: &[(TableColumnId, CellRange)],
) -> FormulaReference {
    let Some((_, range)) = column_ranges
        .iter()
        .find(|(candidate, _)| *candidate == column_id)
    else {
        return match kind {
            StructuredReferenceKind::Column => FormulaReference::DeletedRange,
            StructuredReferenceKind::CurrentRow => FormulaReference::DeletedCell,
        };
    };
    match kind {
        StructuredReferenceKind::Column => {
            let last_row = range.end_exclusive().row() - 1;
            let last_column = range.end_exclusive().column() - 1;
            FormulaReference::Range(FormulaRangeReference::new(
                FormulaSheetReference::Sheet(range.sheet_id()),
                AxisReference::Absolute(range.start().row()),
                AxisReference::Absolute(range.start().column()),
                AxisReference::Absolute(last_row),
                AxisReference::Absolute(last_column),
            ))
        }
        StructuredReferenceKind::CurrentRow => FormulaReference::Cell(FormulaCellReference::new(
            FormulaSheetReference::Sheet(range.sheet_id()),
            AxisReference::Relative(0),
            AxisReference::Absolute(range.start().column()),
        )),
    }
}

fn transform_reference_for_cells_down_insertion(
    reference: &FormulaReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    insertion: CellsDownInsertion,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_cells_down_insertion(target, insertion),
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_cells_right_insertion(target, insertion),
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_cells_up_deletion(target, deletion),
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_cells_left_deletion(target, deletion),
            |sheet, _| sheet.clone(),
        );
    }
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
        FormulaReference::Range(range) => transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_move(target, movement),
            |sheet, target_sheet| {
                transform_sheet_for_range_move(
                    sheet,
                    transformed_formula_address.sheet_id(),
                    target_sheet,
                )
            },
        ),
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
        FormulaReference::Structured(reference) => {
            Ok(FormulaReference::Structured(reference.clone()))
        }
        FormulaReference::InvalidCell => Ok(FormulaReference::InvalidCell),
        FormulaReference::DeletedCell => Ok(FormulaReference::DeletedCell),
        FormulaReference::InvalidRange => Ok(FormulaReference::InvalidRange),
        FormulaReference::DeletedRange => Ok(FormulaReference::DeletedRange),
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| Ok(transform_range_for_column_deletion(target, deletion)),
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_column_insertion(target, insertion).map(Some),
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| transform_range_for_row_insertion(target, insertion).map(Some),
            |sheet, _| sheet.clone(),
        );
    }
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
    if let FormulaReference::Range(range) = reference {
        return transform_range_reference(
            range,
            formula_address,
            transformed_formula_address,
            |target| Ok(transform_range_for_row_deletion(target, deletion)),
            |sheet, _| sheet.clone(),
        );
    }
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

fn transform_range_reference(
    reference: &FormulaRangeReference,
    formula_address: CellAddress,
    transformed_formula_address: CellAddress,
    transform: impl FnOnce(CellRange) -> Result<Option<CellRange>, FormulaStructuralTransformError>,
    transform_sheet: impl FnOnce(&FormulaSheetReference, SheetId) -> FormulaSheetReference,
) -> Result<FormulaReference, FormulaStructuralTransformError> {
    let Some(sheet_id) = reference_sheet(reference.sheet(), formula_address.sheet_id()) else {
        return Ok(FormulaReference::Range(reference.clone()));
    };
    let Some(first) = resolve_range_endpoint(
        formula_address.coordinate(),
        reference.first_row(),
        reference.first_column(),
    ) else {
        return Ok(if formula_address == transformed_formula_address {
            FormulaReference::Range(reference.clone())
        } else {
            FormulaReference::InvalidRange
        });
    };
    let Some(second) = resolve_range_endpoint(
        formula_address.coordinate(),
        reference.second_row(),
        reference.second_column(),
    ) else {
        return Ok(if formula_address == transformed_formula_address {
            FormulaReference::Range(reference.clone())
        } else {
            FormulaReference::InvalidRange
        });
    };
    let range = normalized_range(sheet_id, first, second)?;
    let Some(transformed) = transform(range)? else {
        return Ok(FormulaReference::DeletedRange);
    };
    let end = CellCoordinate::new(
        transformed.end_exclusive().row() - 1,
        transformed.end_exclusive().column() - 1,
    );
    let transformed_first = CellCoordinate::new(
        if first.row() <= second.row() {
            transformed.start().row()
        } else {
            end.row()
        },
        if first.column() <= second.column() {
            transformed.start().column()
        } else {
            end.column()
        },
    );
    let transformed_second = CellCoordinate::new(
        if first.row() <= second.row() {
            end.row()
        } else {
            transformed.start().row()
        },
        if first.column() <= second.column() {
            end.column()
        } else {
            transformed.start().column()
        },
    );
    Ok(FormulaReference::Range(FormulaRangeReference::new(
        transform_sheet(reference.sheet(), transformed.sheet_id()),
        encode_axis(
            reference.first_row(),
            transformed_formula_address.coordinate().row(),
            transformed_first.row(),
        )?,
        encode_axis(
            reference.first_column(),
            transformed_formula_address.coordinate().column(),
            transformed_first.column(),
        )?,
        encode_axis(
            reference.second_row(),
            transformed_formula_address.coordinate().row(),
            transformed_second.row(),
        )?,
        encode_axis(
            reference.second_column(),
            transformed_formula_address.coordinate().column(),
            transformed_second.column(),
        )?,
    )))
}

fn resolve_range_endpoint(
    anchor: CellCoordinate,
    row: AxisReference,
    column: AxisReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), row)?,
        resolve_axis(anchor.column(), column)?,
    ))
}

fn normalized_range(
    sheet_id: SheetId,
    first: CellCoordinate,
    second: CellCoordinate,
) -> Result<CellRange, FormulaStructuralTransformError> {
    let end_row = first
        .row()
        .max(second.row())
        .checked_add(1)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    let end_column = first
        .column()
        .max(second.column())
        .checked_add(1)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    CellRange::new(
        sheet_id,
        CellCoordinate::new(
            first.row().min(second.row()),
            first.column().min(second.column()),
        ),
        CellCoordinate::new(end_row, end_column),
    )
    .map_err(|_| FormulaStructuralTransformError::CoordinateOverflow)
}

fn transform_range_for_row_insertion(
    range: CellRange,
    insertion: RowInsertion,
) -> Result<CellRange, FormulaStructuralTransformError> {
    if range.sheet_id() != insertion.sheet_id() {
        return Ok(range);
    }
    let (start_row, end_row) = insert_interval(
        range.start().row(),
        range.end_exclusive().row(),
        insertion.start_row(),
        insertion.count().get(),
    )?;
    rebuild_range(
        range,
        start_row,
        end_row,
        range.start().column(),
        range.end_exclusive().column(),
    )
}

fn transform_range_for_column_insertion(
    range: CellRange,
    insertion: ColumnInsertion,
) -> Result<CellRange, FormulaStructuralTransformError> {
    if range.sheet_id() != insertion.sheet_id() {
        return Ok(range);
    }
    let (start_column, end_column) = insert_interval(
        range.start().column(),
        range.end_exclusive().column(),
        insertion.start_column(),
        insertion.count().get(),
    )?;
    rebuild_range(
        range,
        range.start().row(),
        range.end_exclusive().row(),
        start_column,
        end_column,
    )
}

fn transform_range_for_row_deletion(range: CellRange, deletion: RowDeletion) -> Option<CellRange> {
    if range.sheet_id() != deletion.sheet_id() {
        return Some(range);
    }
    let (start_row, end_row) = delete_interval(
        range.start().row(),
        range.end_exclusive().row(),
        deletion.start_row(),
        deletion.count().get(),
    )?;
    rebuild_range(
        range,
        start_row,
        end_row,
        range.start().column(),
        range.end_exclusive().column(),
    )
    .ok()
}

fn transform_range_for_column_deletion(
    range: CellRange,
    deletion: ColumnDeletion,
) -> Option<CellRange> {
    if range.sheet_id() != deletion.sheet_id() {
        return Some(range);
    }
    let (start_column, end_column) = delete_interval(
        range.start().column(),
        range.end_exclusive().column(),
        deletion.start_column(),
        deletion.count().get(),
    )?;
    rebuild_range(
        range,
        range.start().row(),
        range.end_exclusive().row(),
        start_column,
        end_column,
    )
    .ok()
}

fn transform_range_for_cells_down_insertion(
    range: CellRange,
    insertion: CellsDownInsertion,
) -> Result<Option<CellRange>, FormulaStructuralTransformError> {
    if range.sheet_id() != insertion.sheet_id() {
        return Ok(Some(range));
    }
    require_lane_coverage(
        range.start().column(),
        range.end_exclusive().column(),
        insertion.start_column(),
        insertion.column_count().get(),
    )?;
    let lane_end = insertion
        .start_column()
        .checked_add(insertion.column_count().get())
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    if range.end_exclusive().column() <= insertion.start_column()
        || range.start().column() >= lane_end
    {
        return Ok(Some(range));
    }
    let (start_row, end_row) = insert_interval(
        range.start().row(),
        range.end_exclusive().row(),
        insertion.start_row(),
        insertion.count().get(),
    )?;
    rebuild_range(
        range,
        start_row,
        end_row,
        range.start().column(),
        range.end_exclusive().column(),
    )
    .map(Some)
}

fn transform_range_for_cells_right_insertion(
    range: CellRange,
    insertion: CellsRightInsertion,
) -> Result<Option<CellRange>, FormulaStructuralTransformError> {
    if range.sheet_id() != insertion.sheet_id() {
        return Ok(Some(range));
    }
    require_lane_coverage(
        range.start().row(),
        range.end_exclusive().row(),
        insertion.start_row(),
        insertion.row_count().get(),
    )?;
    let lane_end = insertion
        .start_row()
        .checked_add(insertion.row_count().get())
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    if range.end_exclusive().row() <= insertion.start_row() || range.start().row() >= lane_end {
        return Ok(Some(range));
    }
    let (start_column, end_column) = insert_interval(
        range.start().column(),
        range.end_exclusive().column(),
        insertion.start_column(),
        insertion.count().get(),
    )?;
    rebuild_range(
        range,
        range.start().row(),
        range.end_exclusive().row(),
        start_column,
        end_column,
    )
    .map(Some)
}

fn transform_range_for_cells_up_deletion(
    range: CellRange,
    deletion: CellsUpDeletion,
) -> Result<Option<CellRange>, FormulaStructuralTransformError> {
    if range.sheet_id() != deletion.sheet_id() {
        return Ok(Some(range));
    }
    require_lane_coverage(
        range.start().column(),
        range.end_exclusive().column(),
        deletion.start_column(),
        deletion.column_count().get(),
    )?;
    let lane_end = deletion
        .start_column()
        .checked_add(deletion.column_count().get())
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    if range.end_exclusive().column() <= deletion.start_column()
        || range.start().column() >= lane_end
    {
        return Ok(Some(range));
    }
    let Some((start_row, end_row)) = delete_interval(
        range.start().row(),
        range.end_exclusive().row(),
        deletion.start_row(),
        deletion.count().get(),
    ) else {
        return Ok(None);
    };
    rebuild_range(
        range,
        start_row,
        end_row,
        range.start().column(),
        range.end_exclusive().column(),
    )
    .map(Some)
}

fn transform_range_for_cells_left_deletion(
    range: CellRange,
    deletion: CellsLeftDeletion,
) -> Result<Option<CellRange>, FormulaStructuralTransformError> {
    if range.sheet_id() != deletion.sheet_id() {
        return Ok(Some(range));
    }
    require_lane_coverage(
        range.start().row(),
        range.end_exclusive().row(),
        deletion.start_row(),
        deletion.row_count().get(),
    )?;
    let lane_end = deletion
        .start_row()
        .checked_add(deletion.row_count().get())
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    if range.end_exclusive().row() <= deletion.start_row() || range.start().row() >= lane_end {
        return Ok(Some(range));
    }
    let Some((start_column, end_column)) = delete_interval(
        range.start().column(),
        range.end_exclusive().column(),
        deletion.start_column(),
        deletion.count().get(),
    ) else {
        return Ok(None);
    };
    rebuild_range(
        range,
        range.start().row(),
        range.end_exclusive().row(),
        start_column,
        end_column,
    )
    .map(Some)
}

fn transform_range_for_move(
    range: CellRange,
    movement: RangeMove,
) -> Result<Option<CellRange>, FormulaStructuralTransformError> {
    if contains_range(movement.source(), range) {
        let start = movement.transform_address(CellAddress::new(range.sheet_id(), range.start()));
        let end = movement.transform_address(CellAddress::new(
            range.sheet_id(),
            CellCoordinate::new(
                range.end_exclusive().row() - 1,
                range.end_exclusive().column() - 1,
            ),
        ));
        return normalized_range(start.sheet_id(), start.coordinate(), end.coordinate()).map(Some);
    }
    if ranges_intersect(movement.source(), range) {
        return Err(FormulaStructuralTransformError::NonRectangularRange);
    }
    if contains_range(movement.target(), range) {
        return Ok(None);
    }
    if ranges_intersect(movement.target(), range) {
        return Err(FormulaStructuralTransformError::NonRectangularRange);
    }
    Ok(Some(range))
}

fn insert_interval(
    start: u32,
    end: u32,
    insertion: u32,
    count: u32,
) -> Result<(u32, u32), FormulaStructuralTransformError> {
    let start = if start >= insertion {
        start.checked_add(count)
    } else {
        Some(start)
    };
    let end = if end > insertion {
        end.checked_add(count)
    } else {
        Some(end)
    };
    Ok((
        start.ok_or(FormulaStructuralTransformError::CoordinateOverflow)?,
        end.ok_or(FormulaStructuralTransformError::CoordinateOverflow)?,
    ))
}

fn delete_interval(start: u32, end: u32, deletion: u32, count: u32) -> Option<(u32, u32)> {
    let map_boundary = |value: u32| value - value.saturating_sub(deletion).min(count);
    let start = map_boundary(start);
    let end = map_boundary(end);
    (start < end).then_some((start, end))
}

fn require_lane_coverage(
    range_start: u32,
    range_end: u32,
    lane_start: u32,
    lane_count: u32,
) -> Result<(), FormulaStructuralTransformError> {
    let lane_end = lane_start
        .checked_add(lane_count)
        .ok_or(FormulaStructuralTransformError::CoordinateOverflow)?;
    let intersects = range_start < lane_end && lane_start < range_end;
    let covers = lane_start <= range_start && lane_end >= range_end;
    if intersects && !covers {
        Err(FormulaStructuralTransformError::NonRectangularRange)
    } else {
        Ok(())
    }
}

fn rebuild_range(
    original: CellRange,
    start_row: u32,
    end_row: u32,
    start_column: u32,
    end_column: u32,
) -> Result<CellRange, FormulaStructuralTransformError> {
    CellRange::new(
        original.sheet_id(),
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )
    .map_err(|_| FormulaStructuralTransformError::CoordinateOverflow)
}

fn contains_range(outer: CellRange, inner: CellRange) -> bool {
    outer.sheet_id() == inner.sheet_id()
        && outer.start().row() <= inner.start().row()
        && outer.start().column() <= inner.start().column()
        && outer.end_exclusive().row() >= inner.end_exclusive().row()
        && outer.end_exclusive().column() >= inner.end_exclusive().column()
}

fn ranges_intersect(left: CellRange, right: CellRange) -> bool {
    left.sheet_id() == right.sheet_id()
        && left.start().row() < right.end_exclusive().row()
        && right.start().row() < left.end_exclusive().row()
        && left.start().column() < right.end_exclusive().column()
        && right.start().column() < left.end_exclusive().column()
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
