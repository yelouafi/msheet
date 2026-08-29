//! Formula-reference contracts for bounded rightward cell insertion.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference, FormulaStructuralTransformError,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellsRightInsertion, SemanticContractVersion, SheetId,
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

fn insertion() -> Result<CellsRightInsertion, Box<dyn Error>> {
    Ok(CellsRightInsertion::new(
        sheet(1)?,
        3,
        NonZeroU32::new(2).ok_or("fixture lane is non-zero")?,
        2,
        NonZeroU32::new(2).ok_or("fixture shift is non-zero")?,
    ))
}

#[test]
fn relative_reference_is_unchanged_when_formula_and_target_move_together()
-> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(0),
        AxisReference::Relative(-1),
    ))?;

    let transformed = original.insert_cells_right(address(1, 3, 4)?, insertion()?)?;

    assert_eq!(transformed, original);
    Ok(())
}

#[test]
fn target_moves_when_formula_is_outside_the_lane() -> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Absolute(3),
        AxisReference::Absolute(3),
    ))?;

    let transformed = original.insert_cells_right(address(1, 0, 0)?, insertion()?)?;

    assert_eq!(
        only_cell_reference(&transformed)?.row(),
        AxisReference::Absolute(3)
    );
    assert_eq!(
        only_cell_reference(&transformed)?.column(),
        AxisReference::Absolute(5)
    );
    Ok(())
}

#[test]
fn moved_formula_reencodes_a_target_outside_the_lane() -> Result<(), Box<dyn Error>> {
    let original = formula(FormulaCellReference::new(
        FormulaSheetReference::Current,
        AxisReference::Relative(-1),
        AxisReference::Relative(-3),
    ))?;

    let transformed = original.insert_cells_right(address(1, 3, 4)?, insertion()?)?;

    assert_eq!(
        only_cell_reference(&transformed)?.row(),
        AxisReference::Relative(-1)
    );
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
    let insertion = CellsRightInsertion::new(sheet(1)?, 3, NonZeroU32::MIN, 0, NonZeroU32::MIN);

    let transformed = original.insert_cells_right(address(1, 3, 0)?, insertion)?;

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
        AxisReference::Absolute(3),
        AxisReference::Absolute(u32::MAX),
    ))?;
    assert_eq!(
        absolute.insert_cells_right(address(1, 0, 0)?, insertion()?),
        Err(FormulaStructuralTransformError::CoordinateOverflow)
    );

    let relative = formula(FormulaCellReference::new(
        FormulaSheetReference::Sheet(sheet(1)?),
        AxisReference::Absolute(3),
        AxisReference::Relative(i32::MAX),
    ))?;
    let insertion = CellsRightInsertion::new(sheet(1)?, 3, NonZeroU32::MIN, 0, NonZeroU32::MIN);
    assert_eq!(
        relative.insert_cells_right(address(2, 0, 0)?, insertion),
        Err(FormulaStructuralTransformError::RelativeOffsetOverflow)
    );
    Ok(())
}
