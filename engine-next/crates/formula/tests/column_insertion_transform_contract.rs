//! Formula-reference contracts for whole-column insertion.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference, FormulaStructuralTransformError,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, ColumnInsertion, SemanticContractVersion, SheetId,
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
    start_column: u32,
    count: u32,
) -> Result<ColumnInsertion, Box<dyn Error>> {
    Ok(ColumnInsertion::new(
        sheet(sheet_token)?,
        start_column,
        NonZeroU32::new(count).ok_or("fixture count must be non-zero")?,
    ))
}

#[test]
fn relative_axis_is_unchanged_when_formula_and_target_move_together() -> Result<(), Box<dyn Error>>
{
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(0),
        AxisReference::Relative(-1),
    ))?;

    let transformed = original.insert_columns(address(1, 1)?, insertion(1, 0, 1)?)?;

    assert_eq!(transformed, original);
    Ok(())
}

#[test]
fn absolute_target_moves_when_only_the_target_crosses_the_insertion() -> Result<(), Box<dyn Error>>
{
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Absolute(0),
        AxisReference::Absolute(3),
    ))?;

    let transformed = original.insert_columns(address(1, 0)?, insertion(1, 2, 2)?)?;

    assert_eq!(
        only_cell_reference(&transformed)?.column(),
        AxisReference::Absolute(5)
    );
    Ok(())
}

#[test]
fn cross_sheet_relative_target_is_reencoded_when_only_the_formula_moves()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Sheet(sheet(2)?),
        AxisReference::Relative(0),
        AxisReference::Relative(-3),
    ))?;

    let transformed = original.insert_columns(address(1, 3)?, insertion(1, 2, 2)?)?;

    assert_eq!(
        only_cell_reference(&transformed)?.column(),
        AxisReference::Relative(-5)
    );
    Ok(())
}

#[test]
fn relocating_an_already_invalid_relative_target_makes_invalidity_durable()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(0),
        AxisReference::Relative(-1),
    ))?;

    let transformed = original.insert_columns(address(1, 0)?, insertion(1, 0, 1)?)?;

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
        AxisReference::Absolute(0),
        AxisReference::Absolute(u32::MAX),
    ))?;
    assert_eq!(
        absolute.insert_columns(address(1, 0)?, insertion(1, 0, 1)?),
        Err(FormulaStructuralTransformError::CoordinateOverflow)
    );

    let relative = formula(FormulaCellReference::new(
        FormulaSheetReference::Sheet(sheet(1)?),
        AxisReference::Relative(0),
        AxisReference::Relative(i32::MAX),
    ))?;
    assert_eq!(
        relative.insert_columns(address(2, 0)?, insertion(1, 0, 1)?),
        Err(FormulaStructuralTransformError::RelativeOffsetOverflow)
    );
    Ok(())
}
