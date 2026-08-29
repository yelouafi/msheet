//! Formula-reference contracts for bounded upward cell deletion.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference, FormulaStructuralTransformError,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellsUpDeletion, SemanticContractVersion, SheetId,
};

fn sheet(token: u128) -> Result<SheetId, Box<dyn Error>> {
    Ok(SheetId::new(token)?)
}

fn address(sheet_token: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        sheet(sheet_token)?,
        CellCoordinate::new(row, column),
    ))
}

fn formula(reference: FormulaReference) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn cell(row: AxisReference, column: AxisReference) -> FormulaReference {
    FormulaReference::Cell(FormulaCellReference::new(
        FormulaSheetReference::Current,
        row,
        column,
    ))
}

fn only_cell_reference(formula: &Formula) -> Result<&FormulaCellReference, Box<dyn Error>> {
    match formula.root().kind() {
        FormulaNodeKind::Reference(FormulaReference::Cell(reference)) => Ok(reference),
        _ => Err("fixture formula must contain one cell reference".into()),
    }
}

fn deletion() -> Result<CellsUpDeletion, Box<dyn Error>> {
    Ok(CellsUpDeletion::new(
        sheet(1)?,
        2,
        NonZeroU32::new(2).ok_or("fixture count is non-zero")?,
        3,
        NonZeroU32::new(2).ok_or("fixture lane is non-zero")?,
    ))
}

#[test]
fn removed_target_becomes_a_permanent_deleted_cell_marker() -> Result<(), Box<dyn Error>> {
    let original = formula(cell(AxisReference::Absolute(3), AxisReference::Absolute(3)))?;

    let transformed = original
        .delete_cells_up(address(1, 0, 0)?, deletion()?)?
        .ok_or("formula survives")?;

    assert!(matches!(
        transformed.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::DeletedCell)
    ));
    Ok(())
}

#[test]
fn deletion_removes_a_formula_in_the_deleted_lane_interval() -> Result<(), Box<dyn Error>> {
    let original = formula(cell(AxisReference::Absolute(0), AxisReference::Absolute(0)))?;

    assert_eq!(
        original.delete_cells_up(address(1, 3, 3)?, deletion()?)?,
        None
    );
    Ok(())
}

#[test]
fn relative_reference_is_unchanged_when_formula_and_target_move_together()
-> Result<(), Box<dyn Error>> {
    let original = formula(cell(
        AxisReference::Relative(-1),
        AxisReference::Relative(0),
    ))?;
    let deletion = CellsUpDeletion::new(sheet(1)?, 0, NonZeroU32::MIN, 3, NonZeroU32::MIN);

    let transformed = original
        .delete_cells_up(address(1, 4, 3)?, deletion)?
        .ok_or("formula survives")?;

    assert_eq!(transformed, original);
    Ok(())
}

#[test]
fn moved_formula_reencodes_a_target_outside_the_lane() -> Result<(), Box<dyn Error>> {
    let original = formula(cell(
        AxisReference::Relative(-3),
        AxisReference::Relative(-1),
    ))?;

    let transformed = original
        .delete_cells_up(address(1, 4, 3)?, deletion()?)?
        .ok_or("formula survives")?;

    assert_eq!(
        only_cell_reference(&transformed)?.row(),
        AxisReference::Relative(-1)
    );
    assert_eq!(
        only_cell_reference(&transformed)?.column(),
        AxisReference::Relative(-1)
    );
    Ok(())
}

#[test]
fn invalid_and_deleted_targets_keep_their_encoded_meaning() -> Result<(), Box<dyn Error>> {
    let invalid = formula(cell(
        AxisReference::Relative(-1),
        AxisReference::Relative(0),
    ))?;
    let invalid_deletion = CellsUpDeletion::new(sheet(1)?, 1, NonZeroU32::MIN, 3, NonZeroU32::MIN);
    let transformed = invalid
        .delete_cells_up(address(1, 0, 3)?, invalid_deletion)?
        .ok_or("formula survives")?;
    assert_eq!(transformed, invalid);

    let overflow_invalid = formula(cell(AxisReference::Relative(1), AxisReference::Relative(0)))?;
    let relocation = CellsUpDeletion::new(sheet(1)?, 0, NonZeroU32::MIN, 3, NonZeroU32::MIN);
    let transformed = overflow_invalid
        .delete_cells_up(address(1, u32::MAX, 3)?, relocation)?
        .ok_or("formula survives")?;
    assert!(matches!(
        transformed.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::InvalidCell)
    ));

    let deleted = formula(FormulaReference::DeletedCell)?;
    let transformed = deleted
        .delete_cells_up(address(1, 4, 3)?, deletion()?)?
        .ok_or("formula survives")?;
    assert_eq!(transformed, deleted);
    Ok(())
}

#[test]
fn relative_offset_overflow_is_a_typed_failure() -> Result<(), Box<dyn Error>> {
    let original = formula(FormulaReference::Cell(FormulaCellReference::new(
        FormulaSheetReference::Sheet(sheet(2)?),
        AxisReference::Relative(i32::MAX),
        AxisReference::Absolute(3),
    )))?;
    let deletion = CellsUpDeletion::new(sheet(1)?, 0, NonZeroU32::MIN, 3, NonZeroU32::MIN);

    assert_eq!(
        original.delete_cells_up(address(1, 1, 3)?, deletion),
        Err(FormulaStructuralTransformError::RelativeOffsetOverflow)
    );
    Ok(())
}
