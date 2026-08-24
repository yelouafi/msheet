//! Typed worksheet commands and their deterministic semantic results.

use msheet_next_semantics::SheetId;

use crate::{CanonicalWorkbook, PrepareError, SheetName, Worksheet};

/// Typed semantic intent accepted by the current workbook command boundary.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum WorkbookCommand {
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
    /// Applies ordered commands to one unpublished candidate atomically.
    Batch {
        /// Commands evaluated against the evolving private candidate.
        commands: Vec<Self>,
    },
}

/// Deterministic semantic output of a prepared command.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CommandResult {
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
    /// Ordered results corresponding to an atomic batch's commands.
    Batch(Vec<Self>),
    /// Calculation was rebuilt without a canonical command.
    Recalculated,
}

pub(crate) struct CommandExecution {
    pub(crate) result: CommandResult,
    pub(crate) next_sheet_token: Option<u128>,
}

pub(crate) fn execute_command(
    canonical: &mut CanonicalWorkbook,
    command: WorkbookCommand,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    match command {
        WorkbookCommand::AddSheet { name } => add_sheet(canonical, name, next_sheet_token),
        WorkbookCommand::RenameSheet { sheet_id, name } => {
            rename_sheet(canonical, sheet_id, name, next_sheet_token)
        }
        WorkbookCommand::DeleteSheet { sheet_id } => {
            delete_sheet(canonical, sheet_id, next_sheet_token)
        }
        WorkbookCommand::Batch { commands } => execute_batch(canonical, commands, next_sheet_token),
    }
}

fn add_sheet(
    canonical: &mut CanonicalWorkbook,
    name: SheetName,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    ensure_unique_name(canonical, &name, None)?;
    let token = next_sheet_token.ok_or(PrepareError::SheetIdentityExhausted)?;
    let sheet_id = SheetId::new(token).map_err(|_| PrepareError::SheetIdentityExhausted)?;
    canonical.push_sheet(Worksheet::new(sheet_id, name));
    Ok(CommandExecution {
        result: CommandResult::SheetAdded { sheet_id },
        next_sheet_token: token.checked_add(1),
    })
}

fn rename_sheet(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    name: SheetName,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    if canonical.sheet(sheet_id).is_none() {
        return Err(PrepareError::UnknownSheet(sheet_id));
    }
    ensure_unique_name(canonical, &name, Some(sheet_id))?;
    canonical.rename_sheet(sheet_id, name);
    Ok(CommandExecution {
        result: CommandResult::SheetRenamed { sheet_id },
        next_sheet_token,
    })
}

fn delete_sheet(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    if canonical.sheet(sheet_id).is_none() {
        return Err(PrepareError::UnknownSheet(sheet_id));
    }
    if canonical.sheets().len() == 1 {
        return Err(PrepareError::CannotDeleteOnlySheet);
    }
    canonical.remove_sheet(sheet_id);
    Ok(CommandExecution {
        result: CommandResult::SheetDeleted { sheet_id },
        next_sheet_token,
    })
}

fn execute_batch(
    canonical: &mut CanonicalWorkbook,
    commands: Vec<WorkbookCommand>,
    mut next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    let mut results = Vec::with_capacity(commands.len());
    for command in commands {
        let execution = execute_command(canonical, command, next_sheet_token)?;
        results.push(execution.result);
        next_sheet_token = execution.next_sheet_token;
    }
    Ok(CommandExecution {
        result: CommandResult::Batch(results),
        next_sheet_token,
    })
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
