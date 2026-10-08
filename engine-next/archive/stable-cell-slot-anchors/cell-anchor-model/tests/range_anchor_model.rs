//! Focused Excel-derived contracts for constant-size rectangular range anchors.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_cell_anchor_spike::{
    AxisMode, RangeAnchorModel, RangeEndpointDescriptor, RangeFormulaInstance, RangeFormulaShape,
    RangeReferenceBinding, RangeReferenceDescriptor, ResolvedRangeReference, SheetIntent,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeMove,
    RowDeletion, RowInsertion, SheetId,
};

fn sheet(token: u128) -> Result<SheetId, Box<dyn Error>> {
    Ok(SheetId::new(token)?)
}

fn address(sheet_id: SheetId, row: u32, column: u32) -> CellAddress {
    CellAddress::new(sheet_id, CellCoordinate::new(row, column))
}

fn range(
    sheet_id: SheetId,
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        sheet_id,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )?)
}

fn endpoint(row: AxisMode, column: AxisMode) -> RangeEndpointDescriptor {
    RangeEndpointDescriptor::new(row, column)
}

fn shape(first: RangeEndpointDescriptor, second: RangeEndpointDescriptor) -> RangeFormulaShape {
    RangeFormulaShape::new(
        0,
        RangeReferenceDescriptor::new(first, second, SheetIntent::Current),
    )
}

fn relative_shape() -> RangeFormulaShape {
    shape(
        endpoint(AxisMode::Relative, AxisMode::Relative),
        endpoint(AxisMode::Relative, AxisMode::Relative),
    )
}

fn bind_range(
    model: &mut RangeAnchorModel,
    owner: CellAddress,
    target: CellRange,
    formula_shape: RangeFormulaShape,
) -> Result<RangeFormulaInstance, Box<dyn Error>> {
    Ok(model.bind_formula(
        owner,
        CellAddress::new(target.sheet_id(), target.start()),
        address(
            target.sheet_id(),
            target.end_exclusive().row() - 1,
            target.end_exclusive().column() - 1,
        ),
        formula_shape,
    )?)
}

fn resolved_range(model: &RangeAnchorModel, instance: RangeFormulaInstance) -> Option<CellRange> {
    match model.resolve_formula_range(instance) {
        ResolvedRangeReference::Range { range, .. } => Some(range),
        ResolvedRangeReference::Deleted
        | ResolvedRangeReference::InvalidRelative
        | ResolvedRangeReference::BrokenSheet => None,
    }
}

fn anchor(
    instance: RangeFormulaInstance,
) -> Result<msheet_next_cell_anchor_spike::RangeAnchorId, Box<dyn Error>> {
    match instance.binding() {
        RangeReferenceBinding::Anchor { anchor, .. } => Ok(anchor),
        RangeReferenceBinding::InvalidRelative(_) | RangeReferenceBinding::BrokenSheet => {
            Err("formula has no live range anchor".into())
        }
    }
}

#[test]
fn a_large_rectangle_and_its_reversed_spelling_share_one_anchor() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let owner = address(sheet_id, 5, 5);
    let first = address(sheet_id, 0, 0);
    let second = address(sheet_id, 999_999, 19_999);
    let mut model = RangeAnchorModel::new();
    let forward = model.bind_formula(owner, first, second, relative_shape())?;
    let reversed = model.bind_formula(owner, second, first, relative_shape())?;

    assert_eq!(model.anchor_count(), 1);
    assert_eq!(anchor(forward)?, anchor(reversed)?);
    let ResolvedRangeReference::Range {
        orientation: reversed_orientation,
        ..
    } = model.resolve_formula_range(reversed)
    else {
        return Err("reversed range did not resolve".into());
    };
    assert!(reversed_orientation.first_row_is_end());
    assert!(reversed_orientation.first_column_is_end());
    Ok(())
}

#[test]
fn excel_range_move_containment_rules_need_no_per_cell_membership() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let owner = address(sheet_id, 0, 23);

    let mut complete = RangeAnchorModel::new();
    let complete_formula = bind_range(
        &mut complete,
        owner,
        range(sheet_id, 0, 0, 3, 1)?,
        relative_shape(),
    )?;
    complete.move_range(RangeMove::new(
        range(sheet_id, 0, 0, 3, 1)?,
        address(sheet_id, 0, 2),
    )?)?;
    assert_eq!(
        resolved_range(&complete, complete_formula),
        Some(range(sheet_id, 0, 2, 3, 3)?)
    );

    let mut containing = RangeAnchorModel::new();
    let containing_formula = bind_range(
        &mut containing,
        owner,
        range(sheet_id, 1, 0, 3, 1)?,
        relative_shape(),
    )?;
    containing.move_range(RangeMove::new(
        range(sheet_id, 0, 0, 4, 2)?,
        address(sheet_id, 0, 3),
    )?)?;
    assert_eq!(
        resolved_range(&containing, containing_formula),
        Some(range(sheet_id, 1, 3, 3, 4)?)
    );

    for source in [range(sheet_id, 1, 0, 2, 1)?, range(sheet_id, 0, 0, 2, 1)?] {
        let mut partial = RangeAnchorModel::new();
        let formula = bind_range(
            &mut partial,
            owner,
            range(sheet_id, 0, 0, 3, 1)?,
            relative_shape(),
        )?;
        partial.move_range(RangeMove::new(source, address(sheet_id, 0, 2))?)?;
        assert_eq!(
            resolved_range(&partial, formula),
            Some(range(sheet_id, 0, 0, 3, 1)?)
        );
    }

    let mut partial_destination = RangeAnchorModel::new();
    let partial_destination_formula = bind_range(
        &mut partial_destination,
        owner,
        range(sheet_id, 0, 0, 3, 1)?,
        relative_shape(),
    )?;
    partial_destination.move_range(RangeMove::new(
        range(sheet_id, 0, 2, 1, 3)?,
        address(sheet_id, 1, 0),
    )?)?;
    assert_eq!(
        resolved_range(&partial_destination, partial_destination_formula),
        Some(range(sheet_id, 0, 0, 3, 1)?)
    );

    for source in [range(sheet_id, 0, 2, 3, 3)?, range(sheet_id, 0, 2, 4, 4)?] {
        let mut overwritten = RangeAnchorModel::new();
        let formula = bind_range(
            &mut overwritten,
            owner,
            range(sheet_id, 0, 0, 3, 1)?,
            relative_shape(),
        )?;
        overwritten.move_range(RangeMove::new(source, address(sheet_id, 0, 0))?)?;
        assert_eq!(
            overwritten.resolve_formula_range(formula),
            ResolvedRangeReference::Deleted
        );
    }
    Ok(())
}

#[test]
fn excel_insert_delete_and_lane_rules_transform_one_rectangle() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let owner = address(sheet_id, 0, 23);

    let insertion_cases = [
        (0, range(sheet_id, 1, 0, 4, 1)?),
        (1, range(sheet_id, 0, 0, 4, 1)?),
        (3, range(sheet_id, 0, 0, 3, 1)?),
    ];
    for (at, expected) in insertion_cases {
        let mut model = RangeAnchorModel::new();
        let formula = bind_range(
            &mut model,
            owner,
            range(sheet_id, 0, 0, 3, 1)?,
            relative_shape(),
        )?;
        model.insert_rows(RowInsertion::new(sheet_id, at, NonZeroU32::MIN))?;
        assert_eq!(resolved_range(&model, formula), Some(expected));
    }

    for at in [0, 1, 2] {
        let mut model = RangeAnchorModel::new();
        let formula = bind_range(
            &mut model,
            owner,
            range(sheet_id, 0, 0, 3, 1)?,
            relative_shape(),
        )?;
        model.delete_rows(RowDeletion::new(sheet_id, at, NonZeroU32::MIN))?;
        assert_eq!(
            resolved_range(&model, formula),
            Some(range(sheet_id, 0, 0, 2, 1)?)
        );
    }

    let mut deleted = RangeAnchorModel::new();
    let deleted_formula = bind_range(
        &mut deleted,
        owner,
        range(sheet_id, 0, 0, 3, 1)?,
        relative_shape(),
    )?;
    deleted.delete_rows(RowDeletion::new(
        sheet_id,
        0,
        NonZeroU32::new(3).ok_or("zero fixture count")?,
    ))?;
    assert_eq!(
        deleted.resolve_formula_range(deleted_formula),
        ResolvedRangeReference::Deleted
    );

    let target = range(sheet_id, 0, 0, 3, 3)?;
    let mut partial_lane = RangeAnchorModel::new();
    let partial_formula = bind_range(&mut partial_lane, owner, target, relative_shape())?;
    partial_lane.insert_cells_down(CellsDownInsertion::new(
        sheet_id,
        1,
        NonZeroU32::MIN,
        0,
        NonZeroU32::new(2).ok_or("zero fixture width")?,
    ))?;
    assert_eq!(resolved_range(&partial_lane, partial_formula), Some(target));

    let mut full_lane = RangeAnchorModel::new();
    let full_formula = bind_range(&mut full_lane, owner, target, relative_shape())?;
    full_lane.insert_cells_down(CellsDownInsertion::new(
        sheet_id,
        1,
        NonZeroU32::MIN,
        0,
        NonZeroU32::new(3).ok_or("zero fixture width")?,
    ))?;
    assert_eq!(
        resolved_range(&full_lane, full_formula),
        Some(range(sheet_id, 0, 0, 4, 3)?)
    );
    Ok(())
}

#[test]
fn column_and_horizontal_lane_transforms_are_symmetric() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let owner = address(sheet_id, 23, 0);
    let target = range(sheet_id, 0, 0, 3, 3)?;
    let mut model = RangeAnchorModel::new();
    let formula = bind_range(&mut model, owner, target, relative_shape())?;

    model.insert_columns(ColumnInsertion::new(sheet_id, 1, NonZeroU32::MIN))?;
    assert_eq!(
        resolved_range(&model, formula),
        Some(range(sheet_id, 0, 0, 3, 4)?)
    );
    model.delete_columns(ColumnDeletion::new(sheet_id, 0, NonZeroU32::MIN))?;
    assert_eq!(
        resolved_range(&model, formula),
        Some(range(sheet_id, 0, 0, 3, 3)?)
    );

    model.insert_cells_right(CellsRightInsertion::new(
        sheet_id,
        0,
        NonZeroU32::new(2).ok_or("zero fixture height")?,
        1,
        NonZeroU32::MIN,
    ))?;
    assert_eq!(resolved_range(&model, formula), Some(target));
    model.insert_cells_right(CellsRightInsertion::new(
        sheet_id,
        0,
        NonZeroU32::new(3).ok_or("zero fixture height")?,
        1,
        NonZeroU32::MIN,
    ))?;
    assert_eq!(
        resolved_range(&model, formula),
        Some(range(sheet_id, 0, 0, 3, 4)?)
    );
    model.delete_cells_left(CellsLeftDeletion::new(
        sheet_id,
        0,
        NonZeroU32::new(3).ok_or("zero fixture height")?,
        1,
        NonZeroU32::MIN,
    ))?;
    assert_eq!(resolved_range(&model, formula), Some(target));

    model.delete_cells_up(CellsUpDeletion::new(
        sheet_id,
        1,
        NonZeroU32::MIN,
        0,
        NonZeroU32::new(3).ok_or("zero fixture width")?,
    ))?;
    assert_eq!(
        resolved_range(&model, formula),
        Some(range(sheet_id, 0, 0, 2, 3)?)
    );
    Ok(())
}

#[test]
fn copied_mixed_endpoints_rebase_and_preserve_reversed_orientation() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let source_owner = address(sheet_id, 3, 3);
    let mut model = RangeAnchorModel::new();
    let formula_shape = shape(
        endpoint(AxisMode::Relative, AxisMode::Relative),
        endpoint(AxisMode::Absolute, AxisMode::Absolute),
    );
    let source = model.bind_formula(
        source_owner,
        address(sheet_id, 1, 1),
        address(sheet_id, 2, 2),
        formula_shape,
    )?;
    assert_eq!(model.formula_text(source_owner, source), "=B2:$C$3");

    let copying = RangeCopy::new(range(sheet_id, 3, 3, 4, 4)?, address(sheet_id, 4, 5))?;
    let (target_owner, copied) = model.copy_formula(source_owner, source, copying)?;
    assert_eq!(target_owner, address(sheet_id, 4, 5));
    assert_eq!(model.formula_text(target_owner, copied), "=D3:$C$3");
    assert_eq!(
        resolved_range(&model, copied),
        Some(range(sheet_id, 2, 2, 3, 4)?)
    );
    let ResolvedRangeReference::Range { orientation, .. } = model.resolve_formula_range(copied)
    else {
        return Err("copied range did not resolve".into());
    };
    assert!(orientation.first_column_is_end());
    Ok(())
}

#[test]
fn invalid_copied_range_encoding_can_recover_on_a_later_copy() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet(1)?;
    let source_owner = address(sheet_id, 0, 1);
    let mut model = RangeAnchorModel::new();
    let source = model.bind_formula(
        source_owner,
        address(sheet_id, 0, 0),
        address(sheet_id, 1, 0),
        relative_shape(),
    )?;
    let first_copy = RangeCopy::new(range(sheet_id, 0, 1, 1, 2)?, address(sheet_id, 0, 0))?;
    let (invalid_owner, invalid) = model.copy_formula(source_owner, source, first_copy)?;
    assert_eq!(invalid_owner, address(sheet_id, 0, 0));
    assert_eq!(
        model.resolve_formula_range(invalid),
        ResolvedRangeReference::InvalidRelative
    );

    let second_copy = RangeCopy::new(range(sheet_id, 0, 0, 1, 1)?, address(sheet_id, 0, 2))?;
    let (recovered_owner, recovered) = model.copy_formula(invalid_owner, invalid, second_copy)?;
    assert_eq!(recovered_owner, address(sheet_id, 0, 2));
    assert_eq!(
        resolved_range(&model, recovered),
        Some(range(sheet_id, 0, 1, 2, 2)?)
    );
    Ok(())
}
