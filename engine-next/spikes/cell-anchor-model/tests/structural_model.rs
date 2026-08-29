//! Focused structural contracts for the experimental stable-slot model.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_cell_anchor_spike::{
    AnchorModel, AnchorState, AxisMode, EffectiveSheetReference, FormulaShape, PrototypeContent,
    ReferenceDescriptor, ResolvedReference, SheetIntent,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeMove,
    RowDeletion, RowInsertion, SheetId,
};

fn address(sheet: SheetId, row: u32, column: u32) -> CellAddress {
    CellAddress::new(sheet, CellCoordinate::new(row, column))
}

fn single_cell_range(address: CellAddress) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        address.sheet_id(),
        address.coordinate(),
        CellCoordinate::new(
            address.coordinate().row() + 1,
            address.coordinate().column() + 1,
        ),
    )?)
}

fn shape(occurrence_id: u32, row: AxisMode, column: AxisMode, sheet: SheetIntent) -> FormulaShape {
    FormulaShape::new(occurrence_id, ReferenceDescriptor::new(row, column, sheet))
}

#[test]
fn referenced_blank_anchor_survives_insert_and_move_without_edge_rewrite()
-> Result<(), Box<dyn Error>> {
    let sheet_one = SheetId::new(1)?;
    let sheet_two = SheetId::new(2)?;
    let target = address(sheet_one, 0, 0);
    let owner = address(sheet_two, 0, 5);
    let mut model = AnchorModel::new();
    model.set_formula(
        owner,
        target,
        shape(
            0,
            AxisMode::Absolute,
            AxisMode::Absolute,
            SheetIntent::Explicit(sheet_one),
        ),
    )?;
    let target_anchor = model
        .anchor_at(target)
        .ok_or("blank target was not materialized")?;
    let original_formula = model.formula_at(owner).ok_or("formula was not installed")?;

    let inserted = model.insert_rows(RowInsertion::new(sheet_one, 0, NonZeroU32::MIN))?;
    let shifted = address(sheet_one, 1, 0);
    assert_eq!(inserted.relocated_anchors, 1);
    assert_eq!(
        model.anchor_state(target_anchor),
        Some(AnchorState::Live(shifted))
    );
    assert_eq!(model.formula_at(owner), Some(original_formula));
    assert_eq!(model.formula_text(owner).as_deref(), Some("=S1!$A$2"));

    let destination = address(sheet_one, 3, 3);
    let moved = model.move_range(RangeMove::new(single_cell_range(shifted)?, destination)?)?;
    assert_eq!(moved.relocated_anchors, 1);
    assert_eq!(moved.transitioned_sheet_edges, 0);
    assert_eq!(
        model.anchor_state(target_anchor),
        Some(AnchorState::Live(destination))
    );
    assert_eq!(model.formula_at(owner), Some(original_formula));
    assert_eq!(model.formula_text(owner).as_deref(), Some("=S1!$D$4"));
    Ok(())
}

#[test]
fn deletion_tombstones_anchor_and_coordinate_reuse_cannot_rebind() -> Result<(), Box<dyn Error>> {
    let sheet_one = SheetId::new(1)?;
    let sheet_two = SheetId::new(2)?;
    let target = address(sheet_one, 0, 0);
    let owner = address(sheet_two, 0, 0);
    let mut model = AnchorModel::new();
    model.set_formula(
        owner,
        target,
        shape(
            0,
            AxisMode::Relative,
            AxisMode::Relative,
            SheetIntent::Explicit(sheet_one),
        ),
    )?;
    let deleted_anchor = model
        .anchor_at(target)
        .ok_or("target was not materialized")?;
    let original_formula = model.formula_at(owner).ok_or("formula was not installed")?;

    let deletion = model.delete_rows(RowDeletion::new(sheet_one, 0, NonZeroU32::MIN))?;
    assert_eq!(deletion.deleted_anchors, 1);
    assert_eq!(
        model.anchor_state(deleted_anchor),
        Some(AnchorState::Deleted)
    );
    assert_eq!(model.formula_at(owner), Some(original_formula));
    assert_eq!(
        model.resolve_formula_reference(owner),
        Some(ResolvedReference::Deleted)
    );
    assert_eq!(model.formula_text(owner).as_deref(), Some("=#REF!"));

    model.set_literal(target, 41)?;
    let replacement = model
        .anchor_at(target)
        .ok_or("replacement slot was not materialized")?;
    assert_ne!(replacement, deleted_anchor);
    assert_eq!(
        model.content_at(target),
        Some(PrototypeContent::Literal(41))
    );
    assert_eq!(
        model.resolve_formula_reference(owner),
        Some(ResolvedReference::Deleted)
    );
    Ok(())
}

#[test]
fn cross_sheet_move_transitions_only_incident_sheet_edge() -> Result<(), Box<dyn Error>> {
    let sheet_one = SheetId::new(1)?;
    let sheet_two = SheetId::new(2)?;
    let moved_target = address(sheet_one, 0, 0);
    let affected_owner = address(sheet_one, 0, 1);
    let stationary_target = address(sheet_one, 0, 3);
    let stationary_owner = address(sheet_one, 0, 4);
    let destination = address(sheet_two, 3, 3);
    let mut model = AnchorModel::new();
    model.set_literal(moved_target, 10)?;
    model.set_literal(stationary_target, 20)?;
    let current_shape = shape(
        0,
        AxisMode::Relative,
        AxisMode::Relative,
        SheetIntent::Current,
    );
    model.set_formula(affected_owner, moved_target, current_shape)?;
    model.set_formula(stationary_owner, stationary_target, current_shape)?;
    let stationary_before = model
        .formula_at(stationary_owner)
        .ok_or("stationary formula was not installed")?;

    let stats = model.move_range(RangeMove::new(
        single_cell_range(moved_target)?,
        destination,
    )?)?;

    assert_eq!(stats.transitioned_sheet_edges, 1);
    assert_eq!(
        model
            .formula_at(affected_owner)
            .ok_or("affected formula disappeared")?
            .effective_sheet(),
        EffectiveSheetReference::Explicit(sheet_two)
    );
    assert_eq!(
        model.formula_text(affected_owner).as_deref(),
        Some("=S2!D4")
    );
    assert_eq!(model.formula_at(stationary_owner), Some(stationary_before));
    assert_eq!(model.formula_text(stationary_owner).as_deref(), Some("=D1"));
    Ok(())
}

#[test]
fn move_overwrite_retires_destination_lineage_but_moves_source_lineage()
-> Result<(), Box<dyn Error>> {
    let sheet = SheetId::new(1)?;
    let source = address(sheet, 0, 0);
    let destination = address(sheet, 3, 3);
    let dependent = address(sheet, 0, 5);
    let mut model = AnchorModel::new();
    model.set_literal(source, 10)?;
    model.set_literal(destination, 20)?;
    model.set_formula(
        dependent,
        destination,
        shape(
            0,
            AxisMode::Relative,
            AxisMode::Relative,
            SheetIntent::Current,
        ),
    )?;
    let source_anchor = model.anchor_at(source).ok_or("source anchor is missing")?;
    let destination_anchor = model
        .anchor_at(destination)
        .ok_or("destination anchor is missing")?;
    let dependent_before = model.formula_at(dependent).ok_or("dependent is missing")?;

    let stats = model.move_range(RangeMove::new(single_cell_range(source)?, destination)?)?;

    assert_eq!(stats.relocated_anchors, 1);
    assert_eq!(stats.deleted_anchors, 1);
    assert_eq!(model.anchor_at(destination), Some(source_anchor));
    assert_eq!(
        model.anchor_state(destination_anchor),
        Some(AnchorState::Deleted)
    );
    assert_eq!(
        model.content_at(destination),
        Some(PrototypeContent::Literal(10))
    );
    assert_eq!(model.formula_at(dependent), Some(dependent_before));
    assert_eq!(
        model.resolve_formula_reference(dependent),
        Some(ResolvedReference::Deleted)
    );
    Ok(())
}

#[test]
fn copy_clones_shape_and_transports_only_relative_axes() -> Result<(), Box<dyn Error>> {
    let sheet = SheetId::new(1)?;
    let source_target = address(sheet, 0, 0);
    let copied_target = address(sheet, 0, 2);
    let source_owner = address(sheet, 1, 1);
    let copied_owner = address(sheet, 3, 3);
    let mut model = AnchorModel::new();
    model.set_literal(source_target, 10)?;
    model.set_literal(copied_target, 20)?;
    model.set_formula(
        source_owner,
        source_target,
        shape(
            7,
            AxisMode::Absolute,
            AxisMode::Relative,
            SheetIntent::Current,
        ),
    )?;

    let stats = model.copy_range(RangeCopy::new(
        single_cell_range(source_owner)?,
        copied_owner,
    )?)?;
    let source_formula = model
        .formula_at(source_owner)
        .ok_or("source formula is missing")?;
    let copied_formula = model
        .formula_at(copied_owner)
        .ok_or("copied formula is missing")?;

    assert_eq!(stats.copied_formula_edges, 1);
    assert_eq!(source_formula.shape(), copied_formula.shape());
    assert_ne!(source_formula.binding(), copied_formula.binding());
    assert_eq!(model.formula_text(source_owner).as_deref(), Some("=A$1"));
    assert_eq!(model.formula_text(copied_owner).as_deref(), Some("=C$1"));
    assert_eq!(
        model.resolve_formula_reference(copied_owner),
        Some(ResolvedReference::Cell(copied_target))
    );
    Ok(())
}

#[test]
fn blank_copy_clears_content_but_preserves_destination_slot_identity() -> Result<(), Box<dyn Error>>
{
    let sheet = SheetId::new(1)?;
    let blank_source = address(sheet, 0, 0);
    let destination = address(sheet, 0, 3);
    let dependent = address(sheet, 0, 4);
    let mut model = AnchorModel::new();
    model.set_literal(destination, 20)?;
    model.set_formula(
        dependent,
        destination,
        shape(
            0,
            AxisMode::Relative,
            AxisMode::Relative,
            SheetIntent::Current,
        ),
    )?;
    let destination_anchor = model
        .anchor_at(destination)
        .ok_or("destination anchor is missing")?;
    let dependent_before = model.formula_at(dependent).ok_or("dependent is missing")?;

    model.copy_range(RangeCopy::new(
        single_cell_range(blank_source)?,
        destination,
    )?)?;

    assert_eq!(model.anchor_at(destination), Some(destination_anchor));
    assert_eq!(model.content_at(destination), None);
    assert_eq!(model.formula_at(dependent), Some(dependent_before));
    assert_eq!(
        model.resolve_formula_reference(dependent),
        Some(ResolvedReference::Cell(destination))
    );
    Ok(())
}

#[test]
fn every_positional_projection_relocates_the_same_lineage() -> Result<(), Box<dyn Error>> {
    let sheet = SheetId::new(1)?;
    let start = address(sheet, 1, 1);
    let mut model = AnchorModel::new();
    model.set_literal(start, 1)?;
    let anchor = model.anchor_at(start).ok_or("anchor is missing")?;

    model.insert_rows(RowInsertion::new(sheet, 0, NonZeroU32::MIN))?;
    model.insert_columns(ColumnInsertion::new(sheet, 0, NonZeroU32::MIN))?;
    model.insert_cells_down(CellsDownInsertion::new(
        sheet,
        0,
        NonZeroU32::MIN,
        2,
        NonZeroU32::MIN,
    ))?;
    model.insert_cells_right(CellsRightInsertion::new(
        sheet,
        3,
        NonZeroU32::MIN,
        0,
        NonZeroU32::MIN,
    ))?;
    assert_eq!(model.anchor_at(address(sheet, 3, 3)), Some(anchor));

    model.delete_rows(RowDeletion::new(sheet, 0, NonZeroU32::MIN))?;
    model.delete_columns(ColumnDeletion::new(sheet, 0, NonZeroU32::MIN))?;
    model.delete_cells_up(CellsUpDeletion::new(
        sheet,
        0,
        NonZeroU32::MIN,
        2,
        NonZeroU32::MIN,
    ))?;
    model.delete_cells_left(CellsLeftDeletion::new(
        sheet,
        1,
        NonZeroU32::MIN,
        0,
        NonZeroU32::MIN,
    ))?;
    assert_eq!(model.anchor_at(start), Some(anchor));
    assert_eq!(model.content_at(start), Some(PrototypeContent::Literal(1)));
    Ok(())
}

#[test]
fn copied_invalid_relative_encoding_can_resolve_in_a_later_copy() -> Result<(), Box<dyn Error>> {
    let sheet = SheetId::new(1)?;
    let target = address(sheet, 0, 0);
    let source_owner = address(sheet, 0, 1);
    let mut model = AnchorModel::new();
    model.set_literal(target, 7)?;
    model.set_formula(
        source_owner,
        target,
        shape(
            0,
            AxisMode::Relative,
            AxisMode::Relative,
            SheetIntent::Current,
        ),
    )?;
    model.copy_range(RangeCopy::new(single_cell_range(source_owner)?, target)?)?;
    assert_eq!(
        model.resolve_formula_reference(target),
        Some(ResolvedReference::InvalidRelative)
    );
    assert_eq!(model.formula_text(target).as_deref(), Some("=#REF!"));

    let recovered_owner = address(sheet, 0, 2);
    model.copy_range(RangeCopy::new(single_cell_range(target)?, recovered_owner)?)?;
    assert_eq!(
        model.resolve_formula_reference(recovered_owner),
        Some(ResolvedReference::Cell(source_owner))
    );
    assert_eq!(model.formula_text(recovered_owner).as_deref(), Some("=B1"));
    Ok(())
}
