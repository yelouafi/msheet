//! Formula-reference contracts for rectangular range moves.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, Formula, FormulaCellReference, FormulaIrVersion, FormulaLookupName,
    FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeId, FormulaNodeKind,
    FormulaReference, FormulaSheetReference, FormulaStructuralTransformError,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, DefinedNameId, RangeMove, SemanticContractVersion,
    SheetId,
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

fn range(
    sheet_token: u128,
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        sheet(sheet_token)?,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )?)
}

fn formula(reference: FormulaReference) -> Result<Formula, Box<dyn Error>> {
    Ok(Formula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(FormulaNodeId::new(0), FormulaNodeKind::Reference(reference)),
    )?)
}

fn cell(
    sheet: FormulaSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> FormulaReference {
    FormulaReference::Cell(FormulaCellReference::new(sheet, row, column))
}

fn only_reference(formula: &Formula) -> Result<&FormulaReference, Box<dyn Error>> {
    match formula.root().kind() {
        FormulaNodeKind::Reference(reference) => Ok(reference),
        _ => Err("fixture formula must contain one reference".into()),
    }
}

fn movement(
    target_sheet: u128,
    target_row: u32,
    target_column: u32,
) -> Result<RangeMove, Box<dyn Error>> {
    Ok(RangeMove::new(
        range(1, 1, 1, 2, 3)?,
        address(target_sheet, target_row, target_column)?,
    )?)
}

#[test]
fn source_targets_follow_the_move_while_destination_only_targets_are_deleted()
-> Result<(), Box<dyn Error>> {
    let movement = movement(1, 4, 5)?;
    let source_target = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Absolute(1),
        AxisReference::Absolute(2),
    ))?;
    let transformed = source_target.move_range(address(1, 0, 0)?, movement, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &cell(
            FormulaSheetReference::Current,
            AxisReference::Absolute(4),
            AxisReference::Absolute(6),
        )
    );

    let destination_target = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Absolute(4),
        AxisReference::Absolute(5),
    ))?;
    let transformed =
        destination_target.move_range(address(1, 0, 0)?, movement, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &FormulaReference::DeletedCell
    );
    Ok(())
}

#[test]
fn formula_and_internal_relative_target_move_together() -> Result<(), Box<dyn Error>> {
    let original = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Relative(0),
        AxisReference::Relative(1),
    ))?;

    let transformed =
        original.move_range(address(1, 1, 1)?, movement(1, 4, 5)?, &mut |_, _| None)?;

    assert_eq!(transformed, original);
    Ok(())
}

#[test]
fn cross_sheet_move_qualifies_old_local_targets_and_preserves_explicit_intent()
-> Result<(), Box<dyn Error>> {
    let movement = movement(2, 4, 5)?;
    let old_local = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Absolute(0),
        AxisReference::Absolute(0),
    ))?;
    let transformed = old_local.move_range(address(1, 1, 1)?, movement, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &cell(
            FormulaSheetReference::Sheet(sheet(1)?),
            AxisReference::Absolute(0),
            AxisReference::Absolute(0),
        )
    );

    let moved_local = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Absolute(1),
        AxisReference::Absolute(2),
    ))?;
    let transformed = moved_local.move_range(address(1, 1, 1)?, movement, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &cell(
            FormulaSheetReference::Current,
            AxisReference::Absolute(4),
            AxisReference::Absolute(6),
        )
    );

    let explicit = formula(cell(
        FormulaSheetReference::Sheet(sheet(1)?),
        AxisReference::Absolute(1),
        AxisReference::Absolute(2),
    ))?;
    let transformed = explicit.move_range(address(1, 1, 1)?, movement, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &cell(
            FormulaSheetReference::Sheet(sheet(2)?),
            AxisReference::Absolute(4),
            AxisReference::Absolute(6),
        )
    );
    Ok(())
}

#[test]
fn cross_sheet_move_freezes_contextual_name_binding_and_old_unresolved_scope()
-> Result<(), Box<dyn Error>> {
    let lookup = FormulaLookupName::from_normalized("rate")?;
    let name_id = DefinedNameId::new(7)?;
    let contextual = formula(FormulaReference::Name(FormulaNameReference::Contextual(
        lookup.clone(),
    )))?;
    let transformed = contextual.move_range(
        address(1, 1, 1)?,
        movement(2, 4, 5)?,
        &mut |sheet_id, name| (sheet_id == sheet(1).ok()? && name == &lookup).then_some(name_id),
    )?;
    assert_eq!(
        only_reference(&transformed)?,
        &FormulaReference::Name(FormulaNameReference::Explicit(name_id))
    );

    let unresolved = formula(FormulaReference::Name(FormulaNameReference::Contextual(
        lookup.clone(),
    )))?;
    let transformed =
        unresolved.move_range(address(1, 1, 1)?, movement(2, 4, 5)?, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &FormulaReference::Name(FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(sheet(1)?)),
            name: lookup,
        })
    );
    Ok(())
}

#[test]
fn invalid_markers_stay_durable_and_relative_overflow_is_typed() -> Result<(), Box<dyn Error>> {
    for reference in [
        FormulaReference::InvalidCell,
        FormulaReference::DeletedCell,
        cell(
            FormulaSheetReference::Broken,
            AxisReference::Absolute(1),
            AxisReference::Absolute(1),
        ),
    ] {
        let original = formula(reference)?;
        assert_eq!(
            original.move_range(address(1, 1, 1)?, movement(2, 4, 5)?, &mut |_, _| None)?,
            original
        );
    }

    let invalid_relative = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Relative(-2),
        AxisReference::Relative(0),
    ))?;
    let transformed =
        invalid_relative.move_range(address(1, 1, 1)?, movement(1, 4, 5)?, &mut |_, _| None)?;
    assert_eq!(
        only_reference(&transformed)?,
        &FormulaReference::InvalidCell
    );

    let original = formula(cell(
        FormulaSheetReference::Current,
        AxisReference::Relative(0),
        AxisReference::Relative(-1),
    ))?;
    let large_move = RangeMove::new(range(1, 0, 0, 1, 1)?, address(1, i32::MAX as u32 + 1, 0)?)?;
    assert_eq!(
        original.move_range(address(1, 0, 1)?, large_move, &mut |_, _| None),
        Err(FormulaStructuralTransformError::RelativeOffsetOverflow)
    );
    Ok(())
}
