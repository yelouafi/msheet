//! Typed worksheet commands and their deterministic semantic results.

use std::num::NonZeroU32;

use msheet_next_formula::ParsedFormula;
use msheet_next_semantics::{
    CellAddress, CellRange, CellsDownInsertion, CellsLeftDeletion, CellsRightInsertion,
    CellsUpDeletion, ColumnDeletion, ColumnInsertion, DefinedNameId, RangeCopy, RangeCopyError,
    RangeMove, RangeMoveError, RowDeletion, RowInsertion, ScalarValue, SheetId, TableColumnId,
    TableId,
};

use crate::defined_name::{
    DefinedNameIdAllocator, define_name, delete_defined_name, rename_defined_name,
};
use crate::formula::prepare_formula;
use crate::spill::SpillClaims;
use crate::structural;
use crate::table::{
    TableColumnIdAllocator, TableIdAllocator, TableIdentityAllocators, create_table, delete_table,
    rename_table, rename_table_column, resize_table, set_table_header_literal, table_header_owner,
};
use crate::{
    CanonicalWorkbook, DefinedNameName, DefinedNameScope, PrepareError, SheetName, TableColumnName,
    TableName, Worksheet,
};

/// Caller-selected resolution for one cross-sheet range-copy conflict between
/// a source worksheet-local name and the destination worksheet's same lookup.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum RangeCopyNameConflictResolution {
    /// Keep the contextual lookup spelling and use the destination definition.
    UseDestination {
        /// Stable source worksheet-local definition that encountered the conflict.
        source_name_id: DefinedNameId,
    },
    /// Copy the source definition into workbook scope under a new name and
    /// rewrite copied contextual occurrences to that name.
    RenameCopied {
        /// Stable source worksheet-local definition that encountered the conflict.
        source_name_id: DefinedNameId,
        /// Caller-supplied non-conflicting workbook name.
        name: DefinedNameName,
    },
}

impl RangeCopyNameConflictResolution {
    /// Returns the source worksheet-local definition receiving this resolution.
    #[must_use]
    pub const fn source_name_id(&self) -> DefinedNameId {
        match self {
            Self::UseDestination { source_name_id } | Self::RenameCopied { source_name_id, .. } => {
                *source_name_id
            }
        }
    }
}

/// One stable defined-name identity allocated as a side effect of range copy.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RangeCopyCreatedName {
    /// Source worksheet-local definition whose meaning was copied.
    pub source_name_id: DefinedNameId,
    /// Newly allocated worksheet-local or workbook definition.
    pub copied_name_id: DefinedNameId,
}

/// Typed semantic intent accepted by the current workbook command boundary.
#[derive(Clone, Debug, PartialEq)]
pub enum WorkbookCommand {
    /// Stores a present, authored typed literal at a positional address.
    SetCellLiteral {
        /// Stable worksheet identity and zero-based cell coordinate.
        address: CellAddress,
        /// Literal value to store and calculate.
        value: ScalarValue,
    },
    /// Resolves and stores parsed formula meaning at a positional address.
    SetCellFormula {
        /// Stable worksheet identity and zero-based cell coordinate.
        address: CellAddress,
        /// Locale-neutral parsed formula meaning.
        formula: ParsedFormula,
    },
    /// Removes canonical content at a positional address.
    ClearCell {
        /// Stable worksheet identity and zero-based cell coordinate.
        address: CellAddress,
    },
    /// Creates one stable defined name targeting a direct cell.
    DefineName {
        /// Canonical display name and normalized lookup key.
        name: DefinedNameName,
        /// Workbook or worksheet lookup scope.
        scope: DefinedNameScope,
        /// Direct-cell target owned by the definition.
        target: CellAddress,
    },
    /// Renames one definition without changing its stable identity.
    RenameDefinedName {
        /// Stable identity of the definition.
        name_id: DefinedNameId,
        /// Replacement canonical spelling.
        name: DefinedNameName,
    },
    /// Deletes one definition by stable identity.
    DeleteDefinedName {
        /// Stable identity of the definition to remove.
        name_id: DefinedNameId,
    },
    /// Creates one stable header-plus-data table.
    CreateTable {
        /// Workbook-wide canonical table spelling.
        name: TableName,
        /// Complete header-plus-data footprint.
        range: CellRange,
        /// Canonical columns in positional order.
        columns: Vec<TableColumnName>,
    },
    /// Renames a table without changing its stable identity.
    RenameTable {
        /// Stable table identity.
        table_id: TableId,
        /// Replacement canonical spelling.
        name: TableName,
    },
    /// Renames one table column without changing its stable identity.
    RenameTableColumn {
        /// Stable owning table identity.
        table_id: TableId,
        /// Stable column identity.
        column_id: TableColumnId,
        /// Replacement canonical spelling.
        name: TableColumnName,
    },
    /// Resizes only the data-row extent while retaining header and columns.
    ResizeTable {
        /// Stable table identity.
        table_id: TableId,
        /// Replacement header-plus-data footprint.
        range: CellRange,
    },
    /// Deletes one table while leaving its cell contents untouched.
    DeleteTable {
        /// Stable table identity.
        table_id: TableId,
    },
    /// Appends a new worksheet in workbook order.
    AddSheet {
        /// Canonical display name and normalized lookup key.
        name: SheetName,
    },
    /// Changes presentation and lookup spelling without changing identity.
    RenameSheet {
        /// Stable identity of the worksheet to rename.
        sheet_id: SheetId,
        /// Replacement canonical name.
        name: SheetName,
    },
    /// Removes a worksheet by stable identity.
    DeleteSheet {
        /// Stable identity of the worksheet to remove.
        sheet_id: SheetId,
    },
    /// Inserts whole empty rows and transforms every implemented positional participant.
    InsertRows {
        /// Stable identity of the worksheet receiving the inserted rows.
        sheet_id: SheetId,
        /// First inserted zero-based row.
        start_row: u32,
        /// Non-zero number of inserted rows.
        count: NonZeroU32,
    },
    /// Inserts empty cells and shifts the bounded column lane downward.
    InsertCellsDown {
        /// Stable identity of the worksheet receiving the inserted cells.
        sheet_id: SheetId,
        /// First zero-based row shifted within the lane.
        start_row: u32,
        /// Non-zero downward shift count.
        count: NonZeroU32,
        /// First zero-based column in the bounded lane.
        start_column: u32,
        /// Non-zero number of columns in the bounded lane.
        column_count: NonZeroU32,
    },
    /// Inserts empty cells and shifts the bounded row lane rightward.
    InsertCellsRight {
        /// Stable identity of the worksheet receiving the inserted cells.
        sheet_id: SheetId,
        /// First zero-based row in the bounded lane.
        start_row: u32,
        /// Non-zero number of rows in the bounded lane.
        row_count: NonZeroU32,
        /// First zero-based column shifted within the lane.
        start_column: u32,
        /// Non-zero rightward shift count.
        count: NonZeroU32,
    },
    /// Deletes cells and shifts the bounded column lane upward.
    DeleteCellsUp {
        /// Stable identity of the worksheet losing the cells.
        sheet_id: SheetId,
        /// First zero-based deleted row within the lane.
        start_row: u32,
        /// Non-zero number of deleted rows and upward shift count.
        count: NonZeroU32,
        /// First zero-based column in the bounded lane.
        start_column: u32,
        /// Non-zero number of columns in the bounded lane.
        column_count: NonZeroU32,
    },
    /// Deletes cells and shifts the bounded row lane leftward.
    DeleteCellsLeft {
        /// Stable identity of the worksheet losing the cells.
        sheet_id: SheetId,
        /// First zero-based row in the bounded lane.
        start_row: u32,
        /// Non-zero number of rows in the bounded lane.
        row_count: NonZeroU32,
        /// First zero-based deleted column within the lane.
        start_column: u32,
        /// Non-zero number of deleted columns and leftward shift count.
        count: NonZeroU32,
    },
    /// Moves one rectangular range with cut-and-overwrite semantics.
    MoveRange {
        /// Non-empty half-open source rectangle.
        source: CellRange,
        /// Target worksheet and top-left coordinate.
        target_start: CellAddress,
    },
    /// Copies one rectangular range with source-retaining overwrite semantics.
    CopyRange {
        /// Non-empty half-open source rectangle.
        source: CellRange,
        /// Target worksheet and top-left coordinate.
        target_start: CellAddress,
        /// Per-source-name choices for conflicts discovered during cross-sheet copy.
        name_conflict_resolutions: Vec<RangeCopyNameConflictResolution>,
    },
    /// Inserts whole empty columns and transforms every implemented positional participant.
    InsertColumns {
        /// Stable identity of the worksheet receiving the inserted columns.
        sheet_id: SheetId,
        /// First inserted zero-based column.
        start_column: u32,
        /// Non-zero number of inserted columns.
        count: NonZeroU32,
    },
    /// Deletes whole columns and transforms every implemented positional participant.
    DeleteColumns {
        /// Stable identity of the worksheet losing the columns.
        sheet_id: SheetId,
        /// First deleted zero-based column.
        start_column: u32,
        /// Non-zero number of deleted columns.
        count: NonZeroU32,
    },
    /// Deletes whole rows and transforms every implemented positional participant.
    DeleteRows {
        /// Stable identity of the worksheet losing the rows.
        sheet_id: SheetId,
        /// First deleted zero-based row.
        start_row: u32,
        /// Non-zero number of deleted rows.
        count: NonZeroU32,
    },
    /// Rebuilds calculated results for the supplied calculation epoch without
    /// changing canonical workbook state.
    Recalculate,
    /// Applies ordered non-batch commands to one unpublished candidate
    /// atomically.
    Batch {
        /// Commands evaluated against the evolving private candidate. Nested
        /// batches are rejected at preparation.
        commands: Vec<Self>,
    },
}

/// Deterministic semantic output of a prepared command.
#[derive(Clone, Debug, PartialEq)]
pub enum CommandResult {
    /// A typed literal was stored at an existing worksheet address.
    CellLiteralSet {
        /// Address whose final command write succeeded.
        address: CellAddress,
    },
    /// A formula was validated, prepared, and stored at an existing address.
    CellFormulaSet {
        /// Address whose final formula write succeeded.
        address: CellAddress,
    },
    /// Canonical content was removed from an existing worksheet address.
    CellCleared {
        /// Address whose final command clear succeeded.
        address: CellAddress,
    },
    /// A stable direct-cell defined name was created.
    NameDefined {
        /// Allocated definition identity.
        name_id: DefinedNameId,
    },
    /// A definition retained its stable identity under rename.
    DefinedNameRenamed {
        /// Renamed definition identity.
        name_id: DefinedNameId,
    },
    /// A definition was deleted.
    DefinedNameDeleted {
        /// Deleted definition identity.
        name_id: DefinedNameId,
    },
    /// A stable table and its columns were allocated.
    TableCreated {
        /// Allocated table identity.
        table_id: TableId,
        /// Allocated column identities in positional order.
        column_ids: Vec<TableColumnId>,
    },
    /// A table retained its stable identity under rename.
    TableRenamed {
        /// Renamed table identity.
        table_id: TableId,
    },
    /// A table column retained its stable identity under rename.
    TableColumnRenamed {
        /// Owning table identity.
        table_id: TableId,
        /// Renamed column identity.
        column_id: TableColumnId,
    },
    /// A table retained its identities under data-row resize.
    TableResized {
        /// Resized table identity.
        table_id: TableId,
    },
    /// A table definition was removed without clearing its cells.
    TableDeleted {
        /// Deleted table identity.
        table_id: TableId,
    },
    /// A worksheet was allocated and appended.
    SheetAdded {
        /// Allocated stable worksheet identity.
        sheet_id: SheetId,
    },
    /// A worksheet retained its stable identity under rename.
    SheetRenamed {
        /// Renamed stable worksheet identity.
        sheet_id: SheetId,
    },
    /// A worksheet was removed.
    SheetDeleted {
        /// Removed stable worksheet identity.
        sheet_id: SheetId,
    },
    /// Whole rows were inserted after complete structural planning.
    RowsInserted {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First inserted zero-based row.
        start_row: u32,
        /// Non-zero number of inserted rows.
        count: NonZeroU32,
    },
    /// Empty cells were inserted and one bounded column lane shifted down.
    CellsInsertedDown {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First zero-based row shifted within the lane.
        start_row: u32,
        /// Non-zero downward shift count.
        count: NonZeroU32,
        /// First zero-based column in the bounded lane.
        start_column: u32,
        /// Non-zero number of columns in the bounded lane.
        column_count: NonZeroU32,
    },
    /// Empty cells were inserted and one bounded row lane shifted right.
    CellsInsertedRight {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First zero-based row in the bounded lane.
        start_row: u32,
        /// Non-zero number of rows in the bounded lane.
        row_count: NonZeroU32,
        /// First zero-based column shifted within the lane.
        start_column: u32,
        /// Non-zero rightward shift count.
        count: NonZeroU32,
    },
    /// Cells were deleted and one bounded column lane shifted up.
    CellsDeletedUp {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First zero-based deleted row within the lane.
        start_row: u32,
        /// Non-zero number of deleted rows and upward shift count.
        count: NonZeroU32,
        /// First zero-based column in the bounded lane.
        start_column: u32,
        /// Non-zero number of columns in the bounded lane.
        column_count: NonZeroU32,
    },
    /// Cells were deleted and one bounded row lane shifted left.
    CellsDeletedLeft {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First zero-based row in the bounded lane.
        start_row: u32,
        /// Non-zero number of rows in the bounded lane.
        row_count: NonZeroU32,
        /// First zero-based deleted column within the lane.
        start_column: u32,
        /// Non-zero number of deleted columns and leftward shift count.
        count: NonZeroU32,
    },
    /// One rectangular range was moved after complete structural planning.
    RangeMoved {
        /// Before-state source rectangle.
        source: CellRange,
        /// Same-shaped destination rectangle.
        target: CellRange,
    },
    /// One rectangular range was copied after complete structural planning.
    RangeCopied {
        /// Before-state source rectangle retained by the command.
        source: CellRange,
        /// Same-shaped destination rectangle.
        target: CellRange,
        /// Stable names allocated while preserving copied contextual meaning.
        created_names: Vec<RangeCopyCreatedName>,
    },
    /// Whole columns were inserted after complete structural planning.
    ColumnsInserted {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First inserted zero-based column.
        start_column: u32,
        /// Non-zero number of inserted columns.
        count: NonZeroU32,
    },
    /// Whole columns were deleted after complete structural planning.
    ColumnsDeleted {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First deleted zero-based column.
        start_column: u32,
        /// Non-zero number of deleted columns.
        count: NonZeroU32,
    },
    /// Whole rows were deleted after complete structural planning.
    RowsDeleted {
        /// Stable identity of the edited worksheet.
        sheet_id: SheetId,
        /// First deleted zero-based row.
        start_row: u32,
        /// Non-zero number of deleted rows.
        count: NonZeroU32,
    },
    /// Ordered results corresponding to an atomic batch's commands.
    Batch(Vec<Self>),
    /// Calculation was rebuilt without a canonical command.
    Recalculated,
}

pub(crate) struct SheetIdAllocator {
    next_token: Option<u128>,
}

struct CommandExecutionState<'a> {
    identities: CommandIdentityAllocators<'a>,
    spill_claims: &'a mut SpillClaims,
}

pub(crate) struct CommandIdentityAllocators<'a> {
    pub(crate) sheet: &'a mut SheetIdAllocator,
    pub(crate) defined_name: &'a mut DefinedNameIdAllocator,
    pub(crate) table: &'a mut TableIdAllocator,
    pub(crate) table_column: &'a mut TableColumnIdAllocator,
}

impl SheetIdAllocator {
    pub(crate) const fn new(next_token: Option<u128>) -> Self {
        Self { next_token }
    }

    pub(crate) fn allocate(&mut self) -> Result<SheetId, PrepareError> {
        let token = self
            .next_token
            .ok_or(PrepareError::SheetIdentityExhausted)?;
        let sheet_id = SheetId::new(token).map_err(|_| PrepareError::SheetIdentityExhausted)?;
        self.next_token = token.checked_add(1);
        Ok(sheet_id)
    }

    pub(crate) const fn next_token(&self) -> Option<u128> {
        self.next_token
    }
}

pub(crate) fn execute_command(
    canonical: &mut CanonicalWorkbook,
    command: WorkbookCommand,
    identities: CommandIdentityAllocators<'_>,
    spill_claims: &mut SpillClaims,
) -> Result<CommandResult, PrepareError> {
    let mut state = CommandExecutionState {
        identities,
        spill_claims,
    };
    execute_command_with_state(canonical, command, &mut state)
}

pub(crate) fn validate_command_boundary(
    command: WorkbookCommand,
) -> Result<WorkbookCommand, PrepareError> {
    let contains_nested_batch = match &command {
        WorkbookCommand::Batch { commands } => commands
            .iter()
            .any(|command| matches!(command, WorkbookCommand::Batch { .. })),
        _ => false,
    };
    if contains_nested_batch {
        discard_command_tree(command);
        Err(PrepareError::NestedBatch)
    } else {
        Ok(command)
    }
}

fn execute_command_with_state(
    canonical: &mut CanonicalWorkbook,
    command: WorkbookCommand,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    match command {
        WorkbookCommand::Batch { commands } => execute_batch(canonical, commands, state),
        command => execute_non_batch_command(canonical, command, state),
    }
}

#[allow(
    clippy::too_many_lines,
    reason = "one exhaustive typed command dispatch keeps command routing visible without shallow forwarding layers"
)]
fn execute_non_batch_command(
    canonical: &mut CanonicalWorkbook,
    command: WorkbookCommand,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    match command {
        WorkbookCommand::SetCellLiteral { address, value } => {
            set_cell_literal(canonical, address, value, state.spill_claims)
        }
        WorkbookCommand::SetCellFormula { address, formula } => {
            set_cell_formula(canonical, address, &formula, state)
        }
        WorkbookCommand::ClearCell { address } => {
            clear_cell(canonical, address, state.spill_claims)
        }
        WorkbookCommand::DefineName {
            name,
            scope,
            target,
        } => define_name(
            canonical,
            name,
            scope,
            target,
            state.identities.defined_name,
        ),
        WorkbookCommand::RenameDefinedName { name_id, name } => {
            rename_defined_name(canonical, name_id, name)
        }
        WorkbookCommand::DeleteDefinedName { name_id } => delete_defined_name(canonical, name_id),
        WorkbookCommand::CreateTable {
            name,
            range,
            columns,
        } => {
            let mut identities = TableIdentityAllocators {
                table: state.identities.table,
                column: state.identities.table_column,
            };
            create_table(
                canonical,
                name,
                range,
                columns,
                &mut identities,
                state.spill_claims,
            )
        }
        WorkbookCommand::RenameTable { table_id, name } => rename_table(canonical, table_id, name),
        WorkbookCommand::RenameTableColumn {
            table_id,
            column_id,
            name,
        } => rename_table_column(canonical, table_id, column_id, name, state.spill_claims),
        WorkbookCommand::ResizeTable { table_id, range } => {
            resize_table(canonical, table_id, range)
        }
        WorkbookCommand::DeleteTable { table_id } => delete_table(canonical, table_id),
        WorkbookCommand::AddSheet { name } => add_sheet(canonical, name, state.identities.sheet),
        WorkbookCommand::RenameSheet { sheet_id, name } => rename_sheet(canonical, sheet_id, name),
        WorkbookCommand::DeleteSheet { sheet_id } => {
            delete_sheet(canonical, sheet_id, state.spill_claims)
        }
        WorkbookCommand::InsertRows {
            sheet_id,
            start_row,
            count,
        } => insert_rows(canonical, sheet_id, start_row, count, state),
        WorkbookCommand::InsertCellsDown {
            sheet_id,
            start_row,
            count,
            start_column,
            column_count,
        } => insert_cells_down(
            canonical,
            CellsDownInsertion::new(sheet_id, start_row, count, start_column, column_count),
            state,
        ),
        WorkbookCommand::InsertCellsRight {
            sheet_id,
            start_row,
            row_count,
            start_column,
            count,
        } => insert_cells_right(
            canonical,
            CellsRightInsertion::new(sheet_id, start_row, row_count, start_column, count),
            state,
        ),
        WorkbookCommand::DeleteCellsUp {
            sheet_id,
            start_row,
            count,
            start_column,
            column_count,
        } => delete_cells_up(
            canonical,
            CellsUpDeletion::new(sheet_id, start_row, count, start_column, column_count),
            state,
        ),
        WorkbookCommand::DeleteCellsLeft {
            sheet_id,
            start_row,
            row_count,
            start_column,
            count,
        } => delete_cells_left(
            canonical,
            CellsLeftDeletion::new(sheet_id, start_row, row_count, start_column, count),
            state,
        ),
        WorkbookCommand::MoveRange {
            source,
            target_start,
        } => move_range(canonical, source, target_start, state),
        WorkbookCommand::CopyRange {
            source,
            target_start,
            name_conflict_resolutions,
        } => copy_range(
            canonical,
            source,
            target_start,
            name_conflict_resolutions,
            state,
        ),
        WorkbookCommand::InsertColumns {
            sheet_id,
            start_column,
            count,
        } => insert_columns(canonical, sheet_id, start_column, count, state),
        WorkbookCommand::DeleteColumns {
            sheet_id,
            start_column,
            count,
        } => delete_columns(canonical, sheet_id, start_column, count, state),
        WorkbookCommand::DeleteRows {
            sheet_id,
            start_row,
            count,
        } => delete_rows(canonical, sheet_id, start_row, count, state),
        WorkbookCommand::Recalculate => Ok(CommandResult::Recalculated),
        WorkbookCommand::Batch { commands } => {
            discard_command_tree(WorkbookCommand::Batch { commands });
            Err(PrepareError::NestedBatch)
        }
    }
}

fn insert_rows(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    let insertion = RowInsertion::new(sheet_id, start_row, count);
    structural::insert_rows(canonical, state.spill_claims, insertion)?;
    Ok(CommandResult::RowsInserted {
        sheet_id,
        start_row,
        count,
    })
}

fn insert_cells_down(
    canonical: &mut CanonicalWorkbook,
    insertion: CellsDownInsertion,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    structural::insert_cells_down(canonical, state.spill_claims, insertion)?;
    Ok(CommandResult::CellsInsertedDown {
        sheet_id: insertion.sheet_id(),
        start_row: insertion.start_row(),
        count: insertion.count(),
        start_column: insertion.start_column(),
        column_count: insertion.column_count(),
    })
}

fn insert_cells_right(
    canonical: &mut CanonicalWorkbook,
    insertion: CellsRightInsertion,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    structural::insert_cells_right(canonical, state.spill_claims, insertion)?;
    Ok(CommandResult::CellsInsertedRight {
        sheet_id: insertion.sheet_id(),
        start_row: insertion.start_row(),
        row_count: insertion.row_count(),
        start_column: insertion.start_column(),
        count: insertion.count(),
    })
}

fn delete_cells_up(
    canonical: &mut CanonicalWorkbook,
    deletion: CellsUpDeletion,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    structural::delete_cells_up(canonical, state.spill_claims, deletion)?;
    Ok(CommandResult::CellsDeletedUp {
        sheet_id: deletion.sheet_id(),
        start_row: deletion.start_row(),
        count: deletion.count(),
        start_column: deletion.start_column(),
        column_count: deletion.column_count(),
    })
}

fn delete_cells_left(
    canonical: &mut CanonicalWorkbook,
    deletion: CellsLeftDeletion,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    structural::delete_cells_left(canonical, state.spill_claims, deletion)?;
    Ok(CommandResult::CellsDeletedLeft {
        sheet_id: deletion.sheet_id(),
        start_row: deletion.start_row(),
        row_count: deletion.row_count(),
        start_column: deletion.start_column(),
        count: deletion.count(),
    })
}

fn move_range(
    canonical: &mut CanonicalWorkbook,
    source: CellRange,
    target_start: CellAddress,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    let movement = RangeMove::new(source, target_start).map_err(|error| match error {
        RangeMoveError::TargetOutOfBounds => {
            PrepareError::StructuralEditCoordinateOverflow(target_start)
        }
    })?;
    structural::move_range(canonical, state.spill_claims, movement)?;
    Ok(CommandResult::RangeMoved {
        source: movement.source(),
        target: movement.target(),
    })
}

fn copy_range(
    canonical: &mut CanonicalWorkbook,
    source: CellRange,
    target_start: CellAddress,
    name_conflict_resolutions: Vec<RangeCopyNameConflictResolution>,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    let copying = RangeCopy::new(source, target_start).map_err(|error| match error {
        RangeCopyError::TargetOutOfBounds => {
            PrepareError::StructuralEditCoordinateOverflow(target_start)
        }
    })?;
    let created_names = structural::copy_range(
        canonical,
        state.spill_claims,
        state.identities.defined_name,
        copying,
        name_conflict_resolutions,
    )?;
    Ok(CommandResult::RangeCopied {
        source: copying.source(),
        target: copying.target(),
        created_names,
    })
}

fn insert_columns(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    let insertion = ColumnInsertion::new(sheet_id, start_column, count);
    structural::insert_columns(
        canonical,
        state.spill_claims,
        state.identities.table_column,
        insertion,
    )?;
    Ok(CommandResult::ColumnsInserted {
        sheet_id,
        start_column,
        count,
    })
}

fn delete_columns(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    start_column: u32,
    count: NonZeroU32,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    let deletion = ColumnDeletion::new(sheet_id, start_column, count);
    structural::delete_columns(canonical, state.spill_claims, deletion)?;
    Ok(CommandResult::ColumnsDeleted {
        sheet_id,
        start_column,
        count,
    })
}

fn delete_rows(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    start_row: u32,
    count: NonZeroU32,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    let deletion = RowDeletion::new(sheet_id, start_row, count);
    structural::delete_rows(canonical, state.spill_claims, deletion)?;
    Ok(CommandResult::RowsDeleted {
        sheet_id,
        start_row,
        count,
    })
}

fn set_cell_formula(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    formula: &ParsedFormula,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    if let Some((table_id, column_id)) = table_header_owner(canonical, address) {
        return Err(PrepareError::FormulaInTableHeader {
            table_id,
            column_id,
        });
    }
    let content = prepare_formula(formula, address, canonical)?;
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .set_content(address.coordinate(), content);
    state.spill_claims.note_formula_write(address);
    Ok(CommandResult::CellFormulaSet { address })
}

fn set_cell_literal(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    value: ScalarValue,
    spill_claims: &mut SpillClaims,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    if table_header_owner(canonical, address).is_some() {
        set_table_header_literal(canonical, address, value, spill_claims)?;
        return Ok(CommandResult::CellLiteralSet { address });
    }
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .set_literal(address.coordinate(), value);
    spill_claims.note_literal_write(address);
    Ok(CommandResult::CellLiteralSet { address })
}

fn clear_cell(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    spill_claims: &mut SpillClaims,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    if set_table_header_literal(canonical, address, ScalarValue::Blank, spill_claims)? {
        return Ok(CommandResult::CellLiteralSet { address });
    }
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .clear_cell(address.coordinate());
    spill_claims.note_clear(address);
    Ok(CommandResult::CellCleared { address })
}

fn add_sheet(
    canonical: &mut CanonicalWorkbook,
    name: SheetName,
    sheet_ids: &mut SheetIdAllocator,
) -> Result<CommandResult, PrepareError> {
    ensure_unique_name(canonical, &name, None)?;
    let sheet_id = sheet_ids.allocate()?;
    canonical.push_sheet(Worksheet::new(sheet_id, name));
    Ok(CommandResult::SheetAdded { sheet_id })
}

fn rename_sheet(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    name: SheetName,
) -> Result<CommandResult, PrepareError> {
    canonical
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    ensure_unique_name(canonical, &name, Some(sheet_id))?;
    canonical
        .sheet_mut(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?
        .rename(name);
    Ok(CommandResult::SheetRenamed { sheet_id })
}

fn delete_sheet(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    spill_claims: &mut SpillClaims,
) -> Result<CommandResult, PrepareError> {
    if canonical.sheet(sheet_id).is_none() {
        return Err(PrepareError::UnknownSheet(sheet_id));
    }
    if canonical.sheets().len() == 1 {
        return Err(PrepareError::CannotDeleteOnlySheet);
    }
    canonical
        .remove_sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?;
    canonical.remove_worksheet_names(sheet_id);
    canonical.remove_sheet_tables(sheet_id);
    spill_claims.remove_sheet(sheet_id);
    Ok(CommandResult::SheetDeleted { sheet_id })
}

fn execute_batch(
    canonical: &mut CanonicalWorkbook,
    commands: Vec<WorkbookCommand>,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    if commands
        .iter()
        .any(|command| matches!(command, WorkbookCommand::Batch { .. }))
    {
        discard_command_tree(WorkbookCommand::Batch { commands });
        return Err(PrepareError::NestedBatch);
    }
    let mut results = Vec::with_capacity(commands.len());
    for command in commands {
        results.push(execute_non_batch_command(canonical, command, state)?);
    }
    Ok(CommandResult::Batch(results))
}

fn discard_command_tree(command: WorkbookCommand) {
    let mut pending = vec![command];
    while let Some(command) = pending.pop() {
        if let WorkbookCommand::Batch { mut commands } = command {
            pending.append(&mut commands);
        }
    }
}

fn ensure_unique_name(
    canonical: &CanonicalWorkbook,
    name: &SheetName,
    excluded_sheet: Option<SheetId>,
) -> Result<(), PrepareError> {
    let duplicate = canonical.sheets().iter().any(|sheet| {
        Some(sheet.id()) != excluded_sheet && sheet.name().lookup_key() == name.lookup_key()
    });
    if duplicate {
        Err(PrepareError::DuplicateSheetName(name.clone()))
    } else {
        Ok(())
    }
}

fn ensure_sheet_exists(
    canonical: &CanonicalWorkbook,
    sheet_id: SheetId,
) -> Result<(), PrepareError> {
    canonical
        .sheet(sheet_id)
        .map(|_| ())
        .ok_or(PrepareError::UnknownSheet(sheet_id))
}

#[cfg(test)]
mod tests;
