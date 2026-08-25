//! Typed worksheet commands and their deterministic semantic results.

use msheet_next_formula::{LosslessFormulaSyntax, ParsedFormula};
use msheet_next_semantics::{CellAddress, ScalarValue, SheetId};

use crate::formula::{prepare_formula, refresh_sheet_reference_presentations};
use crate::{CanonicalWorkbook, PrepareError, SheetName, Worksheet};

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
        /// Optional validated lossless presentation for this exact tree.
        presentation: Option<LosslessFormulaSyntax>,
    },
    /// Removes canonical content at a positional address.
    ClearCell {
        /// Stable worksheet identity and zero-based cell coordinate.
        address: CellAddress,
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
    /// Applies ordered commands to one unpublished candidate atomically.
    Batch {
        /// Commands evaluated against the evolving private candidate.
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
        WorkbookCommand::SetCellLiteral { address, value } => {
            set_cell_literal(canonical, address, value, next_sheet_token)
        }
        WorkbookCommand::SetCellFormula {
            address,
            formula,
            presentation,
        } => set_cell_formula(canonical, address, &formula, presentation, next_sheet_token),
        WorkbookCommand::ClearCell { address } => clear_cell(canonical, address, next_sheet_token),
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

fn set_cell_formula(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    formula: &ParsedFormula,
    presentation: Option<LosslessFormulaSyntax>,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    let content = prepare_formula(formula, presentation, address, canonical)?;
    canonical.set_cell_content(address, content);
    Ok(CommandExecution {
        result: CommandResult::CellFormulaSet { address },
        next_sheet_token,
    })
}

fn set_cell_literal(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    value: ScalarValue,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    canonical.set_cell_literal(address, value);
    Ok(CommandExecution {
        result: CommandResult::CellLiteralSet { address },
        next_sheet_token,
    })
}

fn clear_cell(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    next_sheet_token: Option<u128>,
) -> Result<CommandExecution, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    canonical.clear_cell(address);
    Ok(CommandExecution {
        result: CommandResult::CellCleared { address },
        next_sheet_token,
    })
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
    let previous_display = canonical
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?
        .name()
        .display()
        .to_owned();
    ensure_unique_name(canonical, &name, Some(sheet_id))?;
    let presentation_changed = previous_display != name.display();
    canonical.rename_sheet(sheet_id, name);
    if presentation_changed {
        refresh_sheet_reference_presentations(canonical, sheet_id);
    }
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
    refresh_sheet_reference_presentations(canonical, sheet_id);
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

fn ensure_sheet_exists(
    canonical: &CanonicalWorkbook,
    sheet_id: SheetId,
) -> Result<(), PrepareError> {
    canonical
        .sheet(sheet_id)
        .map(|_| ())
        .ok_or(PrepareError::UnknownSheet(sheet_id))
}
