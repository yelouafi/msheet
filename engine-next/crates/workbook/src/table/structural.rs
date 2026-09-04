//! Before-state table planning for worksheet structural edits.

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, CellsDownInsertion, CellsLeftDeletion,
    CellsRightInsertion, CellsUpDeletion, ColumnDeletion, ColumnInsertion, RangeCopy, RangeMove,
    RowDeletion, RowInsertion, TableId,
};

use crate::spill::SpillClaims;
use crate::{CanonicalWorkbook, PrepareError, TableColumn};

use super::header::{next_generated_column_name, write_header_literal};
use super::{Table, TableColumnIdAllocator, ranges_intersect};

/// Detached table replacements and header writes derived from one immutable
/// pre-edit workbook state.
pub(crate) struct TableEditPlan {
    replacements: Vec<Table>,
    header_writes: Vec<(CellAddress, String)>,
}

impl TableEditPlan {
    fn new() -> Self {
        Self {
            replacements: Vec::new(),
            header_writes: Vec::new(),
        }
    }

    /// Applies the already-validated table projection after the generic grid
    /// transform has consumed the same before-state.
    pub(crate) fn apply(
        self,
        canonical: &mut CanonicalWorkbook,
        spill_claims: &mut SpillClaims,
    ) -> Result<(), PrepareError> {
        for replacement in self.replacements {
            let table_id = replacement.id();
            *canonical
                .table_mut(table_id)
                .ok_or(PrepareError::UnknownTable(table_id))? = replacement;
        }
        for (address, display) in self.header_writes {
            write_header_literal(canonical, address, &display, spill_claims)?;
        }
        Ok(())
    }
}

pub(crate) fn plan_row_insertion(
    canonical: &CanonicalWorkbook,
    insertion: RowInsertion,
) -> Result<TableEditPlan, PrepareError> {
    let mut plan = TableEditPlan::new();
    for table in canonical.tables() {
        let range = table.range();
        if range.sheet_id() != insertion.sheet_id()
            || insertion.start_row() >= range.end_exclusive().row()
        {
            continue;
        }
        let replacement_range = if insertion.start_row() <= range.start().row() {
            shift_range(range, insertion.count().get(), 0)?
        } else {
            expand_range_end(range, insertion.count().get(), 0)?
        };
        plan.replacements.push(rebuild_table(
            table,
            replacement_range,
            table.columns().to_vec(),
        )?);
    }
    Ok(plan)
}

pub(crate) fn plan_row_deletion(
    canonical: &CanonicalWorkbook,
    deletion: RowDeletion,
) -> Result<TableEditPlan, PrepareError> {
    let mut plan = TableEditPlan::new();
    let deleted_end = u64::from(deletion.start_row()) + u64::from(deletion.count().get());
    for table in canonical.tables() {
        let range = table.range();
        if range.sheet_id() != deletion.sheet_id()
            || deletion.start_row() >= range.end_exclusive().row()
        {
            continue;
        }
        let replacement_range = if deleted_end <= u64::from(range.start().row()) {
            shift_range_back(range, deletion.count().get(), 0)?
        } else {
            let contained_in_data = deletion.start_row() > range.start().row()
                && deleted_end <= u64::from(range.end_exclusive().row());
            let remaining_height = range.end_exclusive().row() - range.start().row();
            if !contained_in_data || deletion.count().get() >= remaining_height - 1 {
                return Err(touches(table.id()));
            }
            shrink_range_end(range, deletion.count().get(), 0)?
        };
        plan.replacements.push(rebuild_table(
            table,
            replacement_range,
            table.columns().to_vec(),
        )?);
    }
    Ok(plan)
}

pub(crate) fn plan_column_insertion(
    canonical: &CanonicalWorkbook,
    insertion: ColumnInsertion,
    column_ids: &mut TableColumnIdAllocator,
) -> Result<TableEditPlan, PrepareError> {
    let mut plan = TableEditPlan::new();
    for table in canonical.tables() {
        let range = table.range();
        if range.sheet_id() != insertion.sheet_id()
            || insertion.start_column() >= range.end_exclusive().column()
        {
            continue;
        }
        if insertion.start_column() <= range.start().column() {
            let replacement_range = shift_range(range, 0, insertion.count().get())?;
            plan.replacements.push(rebuild_table(
                table,
                replacement_range,
                table.columns().to_vec(),
            )?);
            continue;
        }

        let replacement_range = expand_range_end(range, 0, insertion.count().get())?;
        let insertion_index = usize::try_from(insertion.start_column() - range.start().column())
            .map_err(|_| touches(table.id()))?;
        let mut columns = table.columns().to_vec();
        for ordinal in 0..insertion.count().get() {
            let column_id = column_ids.allocate()?;
            let name = next_generated_column_name(table.id(), &columns)?;
            let display = name.display().to_owned();
            let index = insertion_index
                .checked_add(usize::try_from(ordinal).map_err(|_| touches(table.id()))?)
                .ok_or_else(|| touches(table.id()))?;
            columns.insert(index, TableColumn::new(column_id, name));
            let header_column = insertion
                .start_column()
                .checked_add(ordinal)
                .ok_or_else(|| coordinate_overflow(range))?;
            plan.header_writes.push((
                CellAddress::new(
                    range.sheet_id(),
                    CellCoordinate::new(range.start().row(), header_column),
                ),
                display,
            ));
        }
        plan.replacements
            .push(rebuild_table(table, replacement_range, columns)?);
    }
    Ok(plan)
}

pub(crate) fn plan_column_deletion(
    canonical: &CanonicalWorkbook,
    deletion: ColumnDeletion,
) -> Result<TableEditPlan, PrepareError> {
    let mut plan = TableEditPlan::new();
    let deleted_end = u64::from(deletion.start_column()) + u64::from(deletion.count().get());
    for table in canonical.tables() {
        let range = table.range();
        if range.sheet_id() != deletion.sheet_id()
            || deletion.start_column() >= range.end_exclusive().column()
        {
            continue;
        }
        if deleted_end <= u64::from(range.start().column()) {
            let replacement_range = shift_range_back(range, 0, deletion.count().get())?;
            plan.replacements.push(rebuild_table(
                table,
                replacement_range,
                table.columns().to_vec(),
            )?);
            continue;
        }

        let contained = deletion.start_column() >= range.start().column()
            && deleted_end <= u64::from(range.end_exclusive().column());
        let width = range.end_exclusive().column() - range.start().column();
        if !contained || deletion.count().get() >= width {
            return Err(touches(table.id()));
        }
        let first = usize::try_from(deletion.start_column() - range.start().column())
            .map_err(|_| touches(table.id()))?;
        let last = first
            .checked_add(usize::try_from(deletion.count().get()).map_err(|_| touches(table.id()))?)
            .ok_or_else(|| touches(table.id()))?;
        let mut columns = table.columns().to_vec();
        columns.drain(first..last);
        let replacement_range = shrink_range_end(range, 0, deletion.count().get())?;
        plan.replacements
            .push(rebuild_table(table, replacement_range, columns)?);
    }
    Ok(plan)
}

fn rebuild_table(
    table: &Table,
    range: CellRange,
    columns: Vec<TableColumn>,
) -> Result<Table, PrepareError> {
    Table::new(table.id(), table.name().clone(), range, columns).map_err(|reason| {
        PrepareError::InvalidTableDefinition {
            table_id: table.id(),
            reason,
        }
    })
}

pub(crate) fn plan_insert_cells_down(
    canonical: &CanonicalWorkbook,
    insertion: CellsDownInsertion,
) -> Result<TableEditPlan, PrepareError> {
    plan_partial_axis_edit(
        canonical,
        insertion.sheet_id(),
        TableAxis::Row,
        insertion.start_row(),
        insertion.count().get(),
        insertion.start_column(),
        lane_end(insertion.start_column(), insertion.column_count().get()),
        false,
    )
}

pub(crate) fn plan_delete_cells_up(
    canonical: &CanonicalWorkbook,
    deletion: CellsUpDeletion,
) -> Result<TableEditPlan, PrepareError> {
    plan_partial_axis_edit(
        canonical,
        deletion.sheet_id(),
        TableAxis::Row,
        deletion.start_row(),
        deletion.count().get(),
        deletion.start_column(),
        lane_end(deletion.start_column(), deletion.column_count().get()),
        true,
    )
}

pub(crate) fn plan_insert_cells_right(
    canonical: &CanonicalWorkbook,
    insertion: CellsRightInsertion,
) -> Result<TableEditPlan, PrepareError> {
    plan_partial_axis_edit(
        canonical,
        insertion.sheet_id(),
        TableAxis::Column,
        insertion.start_column(),
        insertion.count().get(),
        insertion.start_row(),
        lane_end(insertion.start_row(), insertion.row_count().get()),
        false,
    )
}

pub(crate) fn plan_delete_cells_left(
    canonical: &CanonicalWorkbook,
    deletion: CellsLeftDeletion,
) -> Result<TableEditPlan, PrepareError> {
    plan_partial_axis_edit(
        canonical,
        deletion.sheet_id(),
        TableAxis::Column,
        deletion.start_column(),
        deletion.count().get(),
        deletion.start_row(),
        lane_end(deletion.start_row(), deletion.row_count().get()),
        true,
    )
}

#[derive(Clone, Copy)]
enum TableAxis {
    Row,
    Column,
}

#[allow(
    clippy::too_many_arguments,
    reason = "the partial-edit guard receives one normalized axis edit without allocating a parallel command type"
)]
fn plan_partial_axis_edit(
    canonical: &CanonicalWorkbook,
    sheet_id: msheet_next_semantics::SheetId,
    axis: TableAxis,
    start: u32,
    count: u32,
    lane_start: u32,
    lane_end: u64,
    deletion: bool,
) -> Result<TableEditPlan, PrepareError> {
    let mut plan = TableEditPlan::new();
    for table in canonical.tables() {
        let range = table.range();
        if range.sheet_id() != sheet_id {
            continue;
        }
        let (active_start, active_end, table_lane_start, table_lane_end) = match axis {
            TableAxis::Row => (
                range.start().row(),
                range.end_exclusive().row(),
                range.start().column(),
                range.end_exclusive().column(),
            ),
            TableAxis::Column => (
                range.start().column(),
                range.end_exclusive().column(),
                range.start().row(),
                range.end_exclusive().row(),
            ),
        };
        if active_end <= start
            || !intervals_overlap(table_lane_start, table_lane_end, lane_start, lane_end)
        {
            continue;
        }
        let lane_covers = lane_start <= table_lane_start && lane_end >= u64::from(table_lane_end);
        let edited_end = u64::from(start) + u64::from(count);
        let translates = lane_covers
            && if deletion {
                edited_end <= u64::from(active_start)
            } else {
                start <= active_start
            };
        if translates {
            let replacement_range = match (axis, deletion) {
                (TableAxis::Row, false) => shift_range(range, count, 0)?,
                (TableAxis::Row, true) => shift_range_back(range, count, 0)?,
                (TableAxis::Column, false) => shift_range(range, 0, count)?,
                (TableAxis::Column, true) => shift_range_back(range, 0, count)?,
            };
            plan.replacements.push(rebuild_table(
                table,
                replacement_range,
                table.columns().to_vec(),
            )?);
        } else {
            return Err(touches(table.id()));
        }
    }
    Ok(plan)
}

pub(crate) fn ensure_range_move_allowed(
    canonical: &CanonicalWorkbook,
    movement: RangeMove,
) -> Result<(), PrepareError> {
    ensure_transfer_ranges_allowed(canonical, movement.source(), movement.target())
}

pub(crate) fn ensure_range_copy_allowed(
    canonical: &CanonicalWorkbook,
    copying: RangeCopy,
) -> Result<(), PrepareError> {
    ensure_transfer_ranges_allowed(canonical, copying.source(), copying.target())
}

fn ensure_transfer_ranges_allowed(
    canonical: &CanonicalWorkbook,
    source: CellRange,
    target: CellRange,
) -> Result<(), PrepareError> {
    for table in canonical.tables() {
        for transferred in [source, target] {
            if ranges_intersect(table.range(), transferred)
                && !range_contains_range(table.data_range(), transferred)
            {
                return Err(touches(table.id()));
            }
        }
    }
    Ok(())
}

fn range_contains_range(outer: CellRange, inner: CellRange) -> bool {
    outer.sheet_id() == inner.sheet_id()
        && outer.start().row() <= inner.start().row()
        && outer.start().column() <= inner.start().column()
        && outer.end_exclusive().row() >= inner.end_exclusive().row()
        && outer.end_exclusive().column() >= inner.end_exclusive().column()
}

fn shift_range(range: CellRange, rows: u32, columns: u32) -> Result<CellRange, PrepareError> {
    let start_row = range.start().row().checked_add(rows);
    let end_row = range.end_exclusive().row().checked_add(rows);
    let start_column = range.start().column().checked_add(columns);
    let end_column = range.end_exclusive().column().checked_add(columns);
    range_from_parts(range, start_row, end_row, start_column, end_column)
}

fn shift_range_back(range: CellRange, rows: u32, columns: u32) -> Result<CellRange, PrepareError> {
    let start_row = range.start().row().checked_sub(rows);
    let end_row = range.end_exclusive().row().checked_sub(rows);
    let start_column = range.start().column().checked_sub(columns);
    let end_column = range.end_exclusive().column().checked_sub(columns);
    range_from_parts(range, start_row, end_row, start_column, end_column)
}

fn expand_range_end(range: CellRange, rows: u32, columns: u32) -> Result<CellRange, PrepareError> {
    range_from_parts(
        range,
        Some(range.start().row()),
        range.end_exclusive().row().checked_add(rows),
        Some(range.start().column()),
        range.end_exclusive().column().checked_add(columns),
    )
}

fn shrink_range_end(range: CellRange, rows: u32, columns: u32) -> Result<CellRange, PrepareError> {
    range_from_parts(
        range,
        Some(range.start().row()),
        range.end_exclusive().row().checked_sub(rows),
        Some(range.start().column()),
        range.end_exclusive().column().checked_sub(columns),
    )
}

fn range_from_parts(
    range: CellRange,
    start_row: Option<u32>,
    end_row: Option<u32>,
    start_column: Option<u32>,
    end_column: Option<u32>,
) -> Result<CellRange, PrepareError> {
    let (Some(start_row), Some(end_row), Some(start_column), Some(end_column)) =
        (start_row, end_row, start_column, end_column)
    else {
        return Err(coordinate_overflow(range));
    };
    CellRange::new(
        range.sheet_id(),
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )
    .map_err(|_| coordinate_overflow(range))
}

fn intervals_overlap(start: u32, end: u32, other_start: u32, other_end: u64) -> bool {
    u64::from(start) < other_end && u64::from(other_start) < u64::from(end)
}

fn lane_end(start: u32, count: u32) -> u64 {
    u64::from(start) + u64::from(count)
}

const fn touches(table_id: TableId) -> PrepareError {
    PrepareError::StructuralEditTouchesTable { table_id }
}

fn coordinate_overflow(range: CellRange) -> PrepareError {
    PrepareError::StructuralEditCoordinateOverflow(CellAddress::new(
        range.sheet_id(),
        range.start(),
    ))
}
