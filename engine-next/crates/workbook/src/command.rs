//! Typed worksheet commands and their deterministic semantic results.

use msheet_next_formula::{LosslessFormulaSyntax, ParsedFormula};
use msheet_next_semantics::{CellAddress, DefinedNameId, ScalarValue, SheetId};

use crate::defined_name::{
    DefinedNameIdAllocator, define_name, delete_defined_name, rename_defined_name,
};
use crate::formula::{
    FormulaInterner, prepare_formula, refresh_defined_name_presentations,
    refresh_sheet_reference_presentations,
};
use crate::spill::SpillProtection;
use crate::{
    CanonicalWorkbook, DefinedNameName, DefinedNameScope, PrepareError, SheetName, Worksheet,
};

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

pub(crate) struct SheetIdAllocator {
    next_token: Option<u128>,
}

struct CommandExecutionState<'a> {
    sheet_ids: &'a mut SheetIdAllocator,
    defined_name_ids: &'a mut DefinedNameIdAllocator,
    spill_protection: &'a mut SpillProtection,
    formula_interner: FormulaInterner,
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
    sheet_ids: &mut SheetIdAllocator,
    defined_name_ids: &mut DefinedNameIdAllocator,
    spill_protection: &mut SpillProtection,
) -> Result<CommandResult, PrepareError> {
    let mut state = CommandExecutionState {
        sheet_ids,
        defined_name_ids,
        spill_protection,
        formula_interner: FormulaInterner::from_canonical(canonical),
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

fn execute_non_batch_command(
    canonical: &mut CanonicalWorkbook,
    command: WorkbookCommand,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    match command {
        WorkbookCommand::SetCellLiteral { address, value } => {
            set_cell_literal(canonical, address, value, state.spill_protection)
        }
        WorkbookCommand::SetCellFormula {
            address,
            formula,
            presentation,
        } => set_cell_formula(canonical, address, &formula, presentation, state),
        WorkbookCommand::ClearCell { address } => {
            clear_cell(canonical, address, state.spill_protection)
        }
        WorkbookCommand::DefineName {
            name,
            scope,
            target,
        } => define_name(canonical, name, scope, target, state.defined_name_ids),
        WorkbookCommand::RenameDefinedName { name_id, name } => {
            rename_defined_name(canonical, name_id, name)
        }
        WorkbookCommand::DeleteDefinedName { name_id } => delete_defined_name(canonical, name_id),
        WorkbookCommand::AddSheet { name } => add_sheet(canonical, name, state.sheet_ids),
        WorkbookCommand::RenameSheet { sheet_id, name } => rename_sheet(canonical, sheet_id, name),
        WorkbookCommand::DeleteSheet { sheet_id } => {
            delete_sheet(canonical, sheet_id, state.spill_protection)
        }
        WorkbookCommand::Recalculate => Ok(CommandResult::Recalculated),
        WorkbookCommand::Batch { commands } => {
            discard_command_tree(WorkbookCommand::Batch { commands });
            Err(PrepareError::NestedBatch)
        }
    }
}

fn set_cell_formula(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    formula: &ParsedFormula,
    presentation: Option<LosslessFormulaSyntax>,
    state: &mut CommandExecutionState<'_>,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    ensure_not_spill_child(address, state.spill_protection)?;
    let content = prepare_formula(
        formula,
        presentation,
        address,
        canonical,
        &mut state.formula_interner,
    )?;
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .set_content(address.coordinate(), content);
    state.spill_protection.release_anchor(address);
    Ok(CommandResult::CellFormulaSet { address })
}

fn set_cell_literal(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    value: ScalarValue,
    spill_protection: &mut SpillProtection,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    ensure_not_spill_child(address, spill_protection)?;
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .set_literal(address.coordinate(), value);
    spill_protection.release_anchor(address);
    Ok(CommandResult::CellLiteralSet { address })
}

fn clear_cell(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
    spill_protection: &mut SpillProtection,
) -> Result<CommandResult, PrepareError> {
    ensure_sheet_exists(canonical, address.sheet_id())?;
    ensure_not_spill_child(address, spill_protection)?;
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or(PrepareError::UnknownSheet(address.sheet_id()))?
        .clear_cell(address.coordinate());
    spill_protection.release_anchor(address);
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
    let previous_display = canonical
        .sheet(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?
        .name()
        .display()
        .to_owned();
    ensure_unique_name(canonical, &name, Some(sheet_id))?;
    let presentation_changed = previous_display != name.display();
    canonical
        .sheet_mut(sheet_id)
        .ok_or(PrepareError::UnknownSheet(sheet_id))?
        .rename(name);
    if presentation_changed {
        refresh_sheet_reference_presentations(canonical, sheet_id);
    }
    Ok(CommandResult::SheetRenamed { sheet_id })
}

fn delete_sheet(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
    spill_protection: &mut SpillProtection,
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
    let removed_names = canonical.remove_worksheet_names(sheet_id);
    refresh_sheet_reference_presentations(canonical, sheet_id);
    for name_id in removed_names {
        refresh_defined_name_presentations(canonical, name_id);
    }
    spill_protection.remove_sheet(sheet_id);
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

fn ensure_not_spill_child(
    address: CellAddress,
    spill_protection: &SpillProtection,
) -> Result<(), PrepareError> {
    spill_protection
        .protecting_anchor(address)
        .map_or(Ok(()), |anchor| {
            Err(PrepareError::SpillChildDestination { address, anchor })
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

#[cfg(test)]
mod tests;
