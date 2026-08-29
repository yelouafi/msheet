//! Formula-reference contracts for whole-column deletion.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, ColumnDeletion, ColumnInsertion, SemanticContractVersion, SheetId,
};

fn sheet(token: u128) -> Result<SheetId, Box<dyn Error>> {
    Ok(SheetId::new(token)?)
}

fn address(sheet_token: u128, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        sheet(sheet_token)?,
        CellCoordinate::new(0, column),
    ))
}

fn formula(reference: FormulaReference) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn cell(column: AxisReference) -> FormulaCellReference {
    FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Absolute(0),
        column,
    )
}

fn deletion(start_column: u32, count: u32) -> Result<ColumnDeletion, Box<dyn Error>> {
    Ok(ColumnDeletion::new(
        sheet(1)?,
        start_column,
        NonZeroU32::new(count).ok_or("fixture count must be non-zero")?,
    ))
}

#[test]
fn removed_target_becomes_a_permanent_deleted_cell_marker() -> Result<(), Box<dyn Error>> {
    let original = formula(FormulaReference::Cell(cell(AxisReference::Absolute(3))))?;

    let transformed = original
        .delete_columns(address(1, 0)?, deletion(3, 1)?)?
        .ok_or("formula survives")?;
    assert!(matches!(
        transformed.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::DeletedCell)
    ));
    Ok(())
}

#[test]
fn later_structural_edits_do_not_transform_or_rebind_a_tombstone() -> Result<(), Box<dyn Error>> {
    let original = formula(FormulaReference::DeletedCell)?;
    let inserted = original.insert_columns(
        address(1, 4)?,
        ColumnInsertion::new(sheet(1)?, 0, NonZeroU32::MIN),
    )?;
    let deleted_again = inserted
        .delete_columns(address(1, 5)?, deletion(0, 1)?)?
        .ok_or("formula survives")?;

    assert_eq!(inserted, original);
    assert_eq!(deleted_again, original);
    Ok(())
}

#[test]
fn deletion_removes_a_formula_in_the_deleted_interval() -> Result<(), Box<dyn Error>> {
    let original = formula(FormulaReference::Cell(cell(AxisReference::Absolute(0))))?;

    assert_eq!(
        original.delete_columns(address(1, 3)?, deletion(3, 2)?)?,
        None
    );
    Ok(())
}

#[test]
fn relative_reference_is_unchanged_when_formula_and_target_move_together()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaReference::Cell(cell(AxisReference::Relative(-1))))?;

    let transformed = original
        .delete_columns(address(1, 4)?, deletion(0, 1)?)?
        .ok_or("formula survives")?;

    assert_eq!(transformed, original);
    Ok(())
}

#[test]
fn relocation_cannot_make_an_overflow_invalid_relative_target_valid() -> Result<(), Box<dyn Error>>
{
    let original = formula(FormulaReference::Cell(cell(AxisReference::Relative(1))))?;

    let transformed = original
        .delete_columns(address(1, u32::MAX)?, deletion(0, 1)?)?
        .ok_or("formula survives")?;

    assert!(matches!(
        transformed.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::InvalidCell)
    ));
    Ok(())
}
