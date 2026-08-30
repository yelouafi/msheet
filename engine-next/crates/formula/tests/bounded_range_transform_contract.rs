//! Structural contracts for durable bounded range references.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, Formula, FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaRangeReference, FormulaReference, FormulaSheetReference,
    FormulaStructuralTransformError,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, RangeMove, RowDeletion, SemanticContractVersion,
    SheetId,
};

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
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

fn range(
    first_row: AxisReference,
    first_column: AxisReference,
    second_row: AxisReference,
    second_column: AxisReference,
) -> FormulaReference {
    FormulaReference::Range(FormulaRangeReference::new(
        FormulaSheetReference::Current,
        first_row,
        first_column,
        second_row,
        second_column,
    ))
}

#[test]
fn copy_preserves_range_endpoint_encodings() -> Result<(), Box<dyn Error>> {
    let original = formula(range(
        AxisReference::Relative(-2),
        AxisReference::Absolute(1),
        AxisReference::Relative(3),
        AxisReference::Absolute(4),
    ))?;
    let copied = original.copy_range(&mut |_| None);
    assert_eq!(copied, original);
    Ok(())
}

#[test]
fn a_fully_contained_range_follows_a_cross_sheet_move() -> Result<(), Box<dyn Error>> {
    let original = formula(range(
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
        AxisReference::Absolute(2),
        AxisReference::Absolute(1),
    ))?;
    let source = CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(0, 0),
        CellCoordinate::new(3, 2),
    )?;
    let movement = RangeMove::new(source, address(2, 4, 3)?)?;
    let moved = original.move_range(address(1, 9, 9)?, movement, &mut |_, _| None)?;

    assert!(matches!(
        moved.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Range(reference))
            if reference.sheet() == &FormulaSheetReference::Sheet(SheetId::new(2)?)
                && reference.first_row() == AxisReference::Absolute(4)
                && reference.first_column() == AxisReference::Absolute(3)
                && reference.second_row() == AxisReference::Absolute(6)
                && reference.second_column() == AxisReference::Absolute(4)
    ));
    Ok(())
}

#[test]
fn a_partial_move_intersection_is_a_typed_failure() -> Result<(), Box<dyn Error>> {
    let original = formula(range(
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
        AxisReference::Absolute(3),
        AxisReference::Absolute(1),
    ))?;
    let source = CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(0, 0),
        CellCoordinate::new(2, 2),
    )?;
    let movement = RangeMove::new(source, address(1, 5, 5)?)?;
    assert_eq!(
        original.move_range(address(1, 9, 9)?, movement, &mut |_, _| None),
        Err(FormulaStructuralTransformError::NonRectangularRange)
    );
    Ok(())
}

#[test]
fn deleting_every_referenced_row_creates_a_permanent_range_tombstone() -> Result<(), Box<dyn Error>>
{
    let original = formula(range(
        AxisReference::Absolute(1),
        AxisReference::Absolute(0),
        AxisReference::Absolute(2),
        AxisReference::Absolute(0),
    ))?;
    let deletion = RowDeletion::new(
        SheetId::new(1)?,
        1,
        std::num::NonZeroU32::new(2).ok_or("non-zero fixture")?,
    );
    let transformed = original
        .delete_rows(address(1, 9, 9)?, deletion)?
        .ok_or("formula survives fixture deletion")?;
    assert!(matches!(
        transformed.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::DeletedRange)
    ));
    Ok(())
}
