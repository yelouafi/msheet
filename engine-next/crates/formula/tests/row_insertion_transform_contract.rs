//! Formula-reference contracts for the first structural command vertical.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference, FormulaStructuralTransformError,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, RowInsertion, SemanticContractVersion, SheetId,
};

fn sheet(token: u128) -> Result<SheetId, Box<dyn Error>> {
    Ok(SheetId::new(token)?)
}

fn address(sheet_token: u128, row: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        sheet(sheet_token)?,
        CellCoordinate::new(row, 0),
    ))
}

fn formula(reference: FormulaCellReference) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(FormulaReference::Cell(reference)),
        ),
    )?)
}

fn only_cell_reference(formula: &Formula) -> Result<&FormulaCellReference, Box<dyn Error>> {
    match formula.root().kind() {
        FormulaNodeKind::Reference(FormulaReference::Cell(reference)) => Ok(reference),
        _ => Err("fixture formula must contain one cell reference".into()),
    }
}

fn insertion(
    sheet_token: u128,
    start_row: u32,
    count: u32,
) -> Result<RowInsertion, Box<dyn Error>> {
    Ok(RowInsertion::new(
        sheet(sheet_token)?,
        start_row,
        NonZeroU32::new(count).ok_or("fixture count must be non-zero")?,
    ))
}

#[test]
fn relative_axis_is_unchanged_when_formula_and_target_move_together() -> Result<(), Box<dyn Error>>
{
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Relative(0),
    ))?;

    let transformed = original.insert_rows(address(1, 1)?, insertion(1, 0, 1)?)?;

    assert_eq!(transformed, original);
    Ok(())
}

#[test]
fn absolute_target_moves_when_only_the_target_crosses_the_insertion() -> Result<(), Box<dyn Error>>
{
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Absolute(3),
        AxisReference::Absolute(0),
    ))?;

    let transformed = original.insert_rows(address(1, 0)?, insertion(1, 2, 2)?)?;

    assert_eq!(
        only_cell_reference(&transformed)?.row(),
        AxisReference::Absolute(5)
    );
    Ok(())
}

#[test]
fn cross_sheet_relative_target_is_reencoded_when_only_the_formula_moves()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Sheet(sheet(2)?),
        AxisReference::Relative(-3),
        AxisReference::Relative(0),
    ))?;

    let transformed = original.insert_rows(address(1, 3)?, insertion(1, 2, 2)?)?;

    assert_eq!(
        only_cell_reference(&transformed)?.row(),
        AxisReference::Relative(-5)
    );
    Ok(())
}

#[test]
fn relocating_an_already_invalid_relative_target_makes_invalidity_durable()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Relative(0),
    ))?;

    let transformed = original.insert_rows(address(1, 0)?, insertion(1, 0, 1)?)?;

    assert!(matches!(
        transformed.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::InvalidCell)
    ));
    Ok(())
}

#[test]
fn target_coordinate_and_relative_offset_overflow_are_typed_failures() -> Result<(), Box<dyn Error>>
{
    let absolute = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Absolute(u32::MAX),
        AxisReference::Absolute(0),
    ))?;
    assert_eq!(
        absolute.insert_rows(address(1, 0)?, insertion(1, 0, 1)?),
        Err(FormulaStructuralTransformError::CoordinateOverflow)
    );

    let relative = formula(FormulaCellReference::new(
        FormulaSheetReference::Sheet(sheet(1)?),
        AxisReference::Relative(i32::MAX),
        AxisReference::Relative(0),
    ))?;
    assert_eq!(
        relative.insert_rows(address(2, 0)?, insertion(1, 0, 1)?),
        Err(FormulaStructuralTransformError::RelativeOffsetOverflow)
    );
    Ok(())
}
