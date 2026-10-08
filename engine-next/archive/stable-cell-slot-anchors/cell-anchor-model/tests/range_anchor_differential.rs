//! Generated comparison with an independent eager rectangular-coordinate oracle.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_cell_anchor_spike::{
    AxisMode, RangeAnchorId, RangeAnchorModel, RangeAnchorState, RangeEndpointDescriptor,
    RangeFormulaShape, RangeReferenceBinding, RangeReferenceDescriptor, SheetIntent,
};
use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeMove, RowDeletion,
    RowInsertion, SheetId,
};

const STEPS: usize = 128;
const ALL_COMMAND_CLASSES: u16 = (1_u16 << 9) - 1;
const SEEDS: [u64; 4] = [
    0xA11C_E002_0000_0001,
    0xA11C_E002_0000_0002,
    0xA11C_E002_0000_0003,
    0xA11C_E002_0000_0004,
];

#[derive(Clone, Copy, Debug)]
enum Command {
    InsertRows(RowInsertion),
    DeleteRows(RowDeletion),
    InsertColumns(ColumnInsertion),
    DeleteColumns(ColumnDeletion),
    InsertCellsDown(CellsDownInsertion),
    DeleteCellsUp(CellsUpDeletion),
    InsertCellsRight(CellsRightInsertion),
    DeleteCellsLeft(CellsLeftDeletion),
    MoveRange(RangeMove),
}

const fn command_class(command: Command) -> u16 {
    1_u16
        << match command {
            Command::InsertRows(_) => 0,
            Command::DeleteRows(_) => 1,
            Command::InsertColumns(_) => 2,
            Command::DeleteColumns(_) => 3,
            Command::InsertCellsDown(_) => 4,
            Command::DeleteCellsUp(_) => 5,
            Command::InsertCellsRight(_) => 6,
            Command::DeleteCellsLeft(_) => 7,
            Command::MoveRange(_) => 8,
        }
}

fn sheet() -> Result<SheetId, Box<dyn Error>> {
    Ok(SheetId::new(1)?)
}

fn address(sheet_id: SheetId, row: u32, column: u32) -> CellAddress {
    CellAddress::new(sheet_id, CellCoordinate::new(row, column))
}

fn cell_range(
    sheet_id: SheetId,
    start_row: u32,
    start_column: u32,
    height: u32,
    width: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        sheet_id,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(start_row + height, start_column + width),
    )?)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn generated_command(state: &mut u64, sheet_id: SheetId) -> Result<Command, Box<dyn Error>> {
    let random = next_random(state);
    let row = u32::try_from((random >> 16) % 12)?;
    let column = u32::try_from((random >> 24) % 12)?;
    let lane =
        NonZeroU32::new(1 + u32::try_from((random >> 32) % 4)?).ok_or("generated lane is empty")?;
    Ok(match random % 9 {
        0 => Command::InsertRows(RowInsertion::new(sheet_id, row, NonZeroU32::MIN)),
        1 => Command::DeleteRows(RowDeletion::new(sheet_id, row, NonZeroU32::MIN)),
        2 => Command::InsertColumns(ColumnInsertion::new(sheet_id, column, NonZeroU32::MIN)),
        3 => Command::DeleteColumns(ColumnDeletion::new(sheet_id, column, NonZeroU32::MIN)),
        4 => Command::InsertCellsDown(CellsDownInsertion::new(
            sheet_id,
            row,
            NonZeroU32::MIN,
            column,
            lane,
        )),
        5 => Command::DeleteCellsUp(CellsUpDeletion::new(
            sheet_id,
            row,
            NonZeroU32::MIN,
            column,
            lane,
        )),
        6 => Command::InsertCellsRight(CellsRightInsertion::new(
            sheet_id,
            row,
            lane,
            column,
            NonZeroU32::MIN,
        )),
        7 => Command::DeleteCellsLeft(CellsLeftDeletion::new(
            sheet_id,
            row,
            lane,
            column,
            NonZeroU32::MIN,
        )),
        _ => {
            let height = 1 + u32::try_from((random >> 40) % 3)?;
            let width = 1 + u32::try_from((random >> 44) % 3)?;
            let source = cell_range(sheet_id, row, column, height, width)?;
            let target = address(
                sheet_id,
                u32::try_from((random >> 48) % 12)?,
                u32::try_from((random >> 52) % 12)?,
            );
            Command::MoveRange(RangeMove::new(source, target)?)
        }
    })
}

fn apply_model(model: &mut RangeAnchorModel, command: Command) -> Result<(), Box<dyn Error>> {
    match command {
        Command::InsertRows(edit) => model.insert_rows(edit).map(|_| ())?,
        Command::DeleteRows(edit) => model.delete_rows(edit).map(|_| ())?,
        Command::InsertColumns(edit) => model.insert_columns(edit).map(|_| ())?,
        Command::DeleteColumns(edit) => model.delete_columns(edit).map(|_| ())?,
        Command::InsertCellsDown(edit) => model.insert_cells_down(edit).map(|_| ())?,
        Command::DeleteCellsUp(edit) => model.delete_cells_up(edit).map(|_| ())?,
        Command::InsertCellsRight(edit) => model.insert_cells_right(edit).map(|_| ())?,
        Command::DeleteCellsLeft(edit) => model.delete_cells_left(edit).map(|_| ())?,
        Command::MoveRange(edit) => model.move_range(edit).map(|_| ())?,
    }
    Ok(())
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
struct EagerRangeOracle(Option<CellRange>);

impl EagerRangeOracle {
    fn apply(&mut self, command: Command) -> Result<(), Box<dyn Error>> {
        let Some(range) = self.0 else {
            return Ok(());
        };
        self.0 = match command {
            Command::InsertRows(edit) => oracle_insert_rows(range, edit)?,
            Command::DeleteRows(edit) => oracle_delete_rows(range, edit)?,
            Command::InsertColumns(edit) => oracle_insert_columns(range, edit)?,
            Command::DeleteColumns(edit) => oracle_delete_columns(range, edit)?,
            Command::InsertCellsDown(edit) => oracle_insert_cells_down(range, edit)?,
            Command::DeleteCellsUp(edit) => oracle_delete_cells_up(range, edit)?,
            Command::InsertCellsRight(edit) => oracle_insert_cells_right(range, edit)?,
            Command::DeleteCellsLeft(edit) => oracle_delete_cells_left(range, edit)?,
            Command::MoveRange(edit) => oracle_move_range(range, edit)?,
        };
        Ok(())
    }
}

fn oracle_insert_rows(
    range: CellRange,
    edit: RowInsertion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id() {
        return Ok(Some(range));
    }
    let (start, end) = eager_insert_interval(
        range.start().row(),
        range.end_exclusive().row(),
        edit.start_row(),
        edit.count().get(),
    )?;
    Ok(Some(with_rows(range, start, end)?))
}

fn oracle_delete_rows(
    range: CellRange,
    edit: RowDeletion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id() {
        return Ok(Some(range));
    }
    let Some((start, end)) = eager_delete_interval(
        range.start().row(),
        range.end_exclusive().row(),
        edit.start_row(),
        edit.count().get(),
    ) else {
        return Ok(None);
    };
    Ok(Some(with_rows(range, start, end)?))
}

fn oracle_insert_columns(
    range: CellRange,
    edit: ColumnInsertion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id() {
        return Ok(Some(range));
    }
    let (start, end) = eager_insert_interval(
        range.start().column(),
        range.end_exclusive().column(),
        edit.start_column(),
        edit.count().get(),
    )?;
    Ok(Some(with_columns(range, start, end)?))
}

fn oracle_delete_columns(
    range: CellRange,
    edit: ColumnDeletion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id() {
        return Ok(Some(range));
    }
    let Some((start, end)) = eager_delete_interval(
        range.start().column(),
        range.end_exclusive().column(),
        edit.start_column(),
        edit.count().get(),
    ) else {
        return Ok(None);
    };
    Ok(Some(with_columns(range, start, end)?))
}

fn oracle_insert_cells_down(
    range: CellRange,
    edit: CellsDownInsertion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id()
        || !eager_covers(
            edit.start_column(),
            edit.column_count().get(),
            range.start().column(),
            range.end_exclusive().column(),
        )
    {
        return Ok(Some(range));
    }
    oracle_insert_rows(
        range,
        RowInsertion::new(edit.sheet_id(), edit.start_row(), edit.count()),
    )
}

fn oracle_delete_cells_up(
    range: CellRange,
    edit: CellsUpDeletion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id()
        || !eager_covers(
            edit.start_column(),
            edit.column_count().get(),
            range.start().column(),
            range.end_exclusive().column(),
        )
    {
        return Ok(Some(range));
    }
    oracle_delete_rows(
        range,
        RowDeletion::new(edit.sheet_id(), edit.start_row(), edit.count()),
    )
}

fn oracle_insert_cells_right(
    range: CellRange,
    edit: CellsRightInsertion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id()
        || !eager_covers(
            edit.start_row(),
            edit.row_count().get(),
            range.start().row(),
            range.end_exclusive().row(),
        )
    {
        return Ok(Some(range));
    }
    oracle_insert_columns(
        range,
        ColumnInsertion::new(edit.sheet_id(), edit.start_column(), edit.count()),
    )
}

fn oracle_delete_cells_left(
    range: CellRange,
    edit: CellsLeftDeletion,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if range.sheet_id() != edit.sheet_id()
        || !eager_covers(
            edit.start_row(),
            edit.row_count().get(),
            range.start().row(),
            range.end_exclusive().row(),
        )
    {
        return Ok(Some(range));
    }
    oracle_delete_columns(
        range,
        ColumnDeletion::new(edit.sheet_id(), edit.start_column(), edit.count()),
    )
}

fn oracle_move_range(
    range: CellRange,
    edit: RangeMove,
) -> Result<Option<CellRange>, Box<dyn Error>> {
    if eager_contains(edit.source(), range) {
        let row_offset = range.start().row() - edit.source().start().row();
        let column_offset = range.start().column() - edit.source().start().column();
        let height = range.end_exclusive().row() - range.start().row();
        let width = range.end_exclusive().column() - range.start().column();
        return Ok(Some(cell_range(
            edit.target().sheet_id(),
            edit.target().start().row() + row_offset,
            edit.target().start().column() + column_offset,
            height,
            width,
        )?));
    }
    Ok((!eager_contains(edit.target(), range)).then_some(range))
}

fn eager_insert_interval(
    start: u32,
    end: u32,
    at: u32,
    count: u32,
) -> Result<(u32, u32), Box<dyn Error>> {
    if at <= start {
        return Ok((
            start.checked_add(count).ok_or("oracle start overflow")?,
            end.checked_add(count).ok_or("oracle end overflow")?,
        ));
    }
    if at < end {
        return Ok((start, end.checked_add(count).ok_or("oracle end overflow")?));
    }
    Ok((start, end))
}

fn eager_delete_interval(start: u32, end: u32, at: u32, count: u32) -> Option<(u32, u32)> {
    let deletion_end = u64::from(at) + u64::from(count);
    let map_start = |boundary: u32| {
        if boundary < at {
            boundary
        } else if u64::from(boundary) < deletion_end {
            at
        } else {
            boundary - count
        }
    };
    let map_end = |boundary: u32| {
        if boundary <= at {
            boundary
        } else if u64::from(boundary) < deletion_end {
            at
        } else {
            boundary - count
        }
    };
    let transformed = (map_start(start), map_end(end));
    (transformed.0 < transformed.1).then_some(transformed)
}

fn with_rows(range: CellRange, start: u32, end: u32) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        range.sheet_id(),
        CellCoordinate::new(start, range.start().column()),
        CellCoordinate::new(end, range.end_exclusive().column()),
    )?)
}

fn with_columns(range: CellRange, start: u32, end: u32) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        range.sheet_id(),
        CellCoordinate::new(range.start().row(), start),
        CellCoordinate::new(range.end_exclusive().row(), end),
    )?)
}

fn eager_covers(lane_start: u32, lane_count: u32, start: u32, end: u32) -> bool {
    lane_start <= start && u64::from(lane_start) + u64::from(lane_count) >= u64::from(end)
}

fn eager_contains(outer: CellRange, inner: CellRange) -> bool {
    outer.sheet_id() == inner.sheet_id()
        && outer.start().row() <= inner.start().row()
        && outer.start().column() <= inner.start().column()
        && outer.end_exclusive().row() >= inner.end_exclusive().row()
        && outer.end_exclusive().column() >= inner.end_exclusive().column()
}

fn model_state(model: &RangeAnchorModel, anchor: RangeAnchorId) -> Option<CellRange> {
    match model.anchor_state(anchor) {
        Some(RangeAnchorState::Live(range)) => Some(range),
        Some(RangeAnchorState::Deleted) | None => None,
    }
}

#[test]
fn generated_rectangular_sequences_match_the_eager_oracle() -> Result<(), Box<dyn Error>> {
    let sheet_id = sheet()?;
    let mut exercised_classes = 0_u16;
    for seed in SEEDS {
        let initial = cell_range(sheet_id, 3, 3, 3, 3)?;
        let mut model = RangeAnchorModel::new();
        let instance = model.bind_formula(
            address(sheet_id, 0, 0),
            address(sheet_id, 3, 3),
            address(sheet_id, 5, 5),
            RangeFormulaShape::new(
                0,
                RangeReferenceDescriptor::new(
                    RangeEndpointDescriptor::new(AxisMode::Absolute, AxisMode::Absolute),
                    RangeEndpointDescriptor::new(AxisMode::Absolute, AxisMode::Absolute),
                    SheetIntent::Current,
                ),
            ),
        )?;
        let RangeReferenceBinding::Anchor { anchor, .. } = instance.binding() else {
            return Err("fixture formula has no live anchor".into());
        };
        let mut oracle = EagerRangeOracle(Some(initial));
        let mut random_state = seed;
        for step in 0..STEPS {
            let command = generated_command(&mut random_state, sheet_id)?;
            exercised_classes |= command_class(command);
            let before_model = model.clone();
            let before_oracle = oracle;
            let model_result = apply_model(&mut model, command);
            let oracle_result = oracle.apply(command);
            match (model_result, oracle_result) {
                (Ok(()), Ok(())) => {}
                (Err(_), Err(_)) => {
                    assert_eq!(model, before_model);
                    assert_eq!(oracle, before_oracle);
                }
                (model_result, oracle_result) => {
                    return Err(format!(
                        "outcome divergence at seed {seed}, step {step}, command {command:?}: model={model_result:?}, oracle={oracle_result:?}"
                    )
                    .into());
                }
            }
            assert_eq!(
                model_state(&model, anchor),
                oracle.0,
                "state divergence at seed {seed}, step {step}, command {command:?}"
            );
        }
    }
    assert_eq!(exercised_classes, ALL_COMMAND_CLASSES);
    Ok(())
}
