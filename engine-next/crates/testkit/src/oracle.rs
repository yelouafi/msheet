//! Deliberately simple eager workbook reference implementation.

use std::collections::BTreeMap;

use msheet_next_formula::{LosslessFormulaSyntax, ParsedFormula};
use msheet_next_semantics::{CalculationEpoch, CellAddress, DefinedNameId, ScalarValue, SheetId};
use msheet_next_workbook::{
    CellContent, CommandResult, DefinedName, DefinedNameName, DefinedNameScope,
    EngineCreationError, PrepareError, SheetName, WorkbookCommand, Worksheet,
};

use crate::oracle_calculation::recalculate;
use crate::oracle_cell::OracleCellContent;
use crate::oracle_formula::{bind_formula, references_defined_name, references_sheet};
use crate::oracle_presentation::reconcile;

/// Eager reference model for validating worksheet, literal, and formula commands.
#[derive(Clone, Debug)]
pub struct EagerWorkbookOracle {
    sheets: Vec<Worksheet>,
    cells: BTreeMap<CellAddress, OracleCellContent>,
    defined_names: Vec<DefinedName>,
    calculated: BTreeMap<CellAddress, ScalarValue>,
    precedents: BTreeMap<CellAddress, Vec<CellAddress>>,
    dependents: BTreeMap<CellAddress, Vec<CellAddress>>,
    next_sheet_token: Option<u128>,
    next_defined_name_token: Option<u128>,
}

impl EagerWorkbookOracle {
    /// Constructs the oracle from one required initial worksheet.
    ///
    /// # Errors
    ///
    /// Returns [`EngineCreationError::SheetIdentityExhausted`] when the
    /// initial identity leaves no token for a later addition.
    pub fn new(initial_sheet: Worksheet) -> Result<Self, EngineCreationError> {
        let next_sheet_token = initial_sheet
            .id()
            .token()
            .checked_add(1)
            .ok_or(EngineCreationError::SheetIdentityExhausted)?;
        Ok(Self {
            sheets: vec![initial_sheet],
            cells: BTreeMap::new(),
            defined_names: Vec::new(),
            calculated: BTreeMap::new(),
            precedents: BTreeMap::new(),
            dependents: BTreeMap::new(),
            next_sheet_token: Some(next_sheet_token),
            next_defined_name_token: Some(1),
        })
    }

    /// Applies one command eagerly and atomically.
    ///
    /// # Errors
    ///
    /// Returns the same semantic precondition categories as the production
    /// command boundary. The oracle remains unchanged on failure.
    pub fn apply(
        &mut self,
        command: WorkbookCommand,
        epoch: &CalculationEpoch,
    ) -> Result<CommandResult, PrepareError> {
        let command = validate_command_boundary(command)?;
        let mut candidate = self.clone();
        let result = candidate.apply_to_candidate(command)?;
        candidate.recalculate(epoch);
        *self = candidate;
        Ok(result)
    }

    /// Returns the current ordered worksheet snapshot.
    #[must_use]
    pub fn sheets(&self) -> &[Worksheet] {
        &self.sheets
    }

    /// Returns the authored literal at an address, or `None` for no canonical
    /// content entry.
    #[must_use]
    pub fn cell(&self, address: CellAddress) -> Option<&ScalarValue> {
        self.content(address)
            .and_then(OracleCellContent::as_literal)
    }

    /// Returns authored canonical content at an address.
    #[must_use]
    pub fn content(&self, address: CellAddress) -> Option<&OracleCellContent> {
        self.cells.get(&address)
    }

    /// Compares independently stored oracle content with a production cell view.
    #[must_use]
    pub fn content_matches(&self, address: CellAddress, actual: Option<&CellContent>) -> bool {
        match (self.content(address), actual) {
            (None, None) => true,
            (Some(expected), Some(actual)) => expected == actual,
            (None, Some(_)) | (Some(_), None) => false,
        }
    }

    /// Returns all authored cell content in deterministic address order.
    #[must_use]
    pub const fn cells(&self) -> &BTreeMap<CellAddress, OracleCellContent> {
        &self.cells
    }

    /// Returns defined names in stable creation order.
    #[must_use]
    pub fn defined_names(&self) -> &[DefinedName] {
        &self.defined_names
    }

    /// Returns the current eager calculated value at an address.
    #[must_use]
    pub fn calculated_value(&self, address: CellAddress) -> Option<&ScalarValue> {
        self.calculated.get(&address)
    }

    /// Returns exact semantic precedents rebuilt independently for the current
    /// oracle state.
    #[must_use]
    pub fn precedents(&self, address: CellAddress) -> &[CellAddress] {
        self.precedents.get(&address).map_or(&[], Vec::as_slice)
    }

    /// Returns exact semantic dependents rebuilt independently for the current
    /// oracle state.
    #[must_use]
    pub fn dependents(&self, address: CellAddress) -> &[CellAddress] {
        self.dependents.get(&address).map_or(&[], Vec::as_slice)
    }

    fn apply_to_candidate(
        &mut self,
        command: WorkbookCommand,
    ) -> Result<CommandResult, PrepareError> {
        match command {
            WorkbookCommand::SetCellLiteral { address, value } => {
                self.set_cell_literal(address, value)
            }
            WorkbookCommand::SetCellFormula {
                address,
                formula,
                presentation,
            } => self.set_cell_formula(address, &formula, presentation),
            WorkbookCommand::ClearCell { address } => self.clear_cell(address),
            WorkbookCommand::DefineName {
                name,
                scope,
                target,
            } => self.define_name(name, scope, target),
            WorkbookCommand::RenameDefinedName { name_id, name } => {
                self.rename_defined_name(name_id, name)
            }
            WorkbookCommand::DeleteDefinedName { name_id } => self.delete_defined_name(name_id),
            WorkbookCommand::AddSheet { name } => self.add_sheet(name),
            WorkbookCommand::RenameSheet { sheet_id, name } => self.rename_sheet(sheet_id, name),
            WorkbookCommand::DeleteSheet { sheet_id } => self.delete_sheet(sheet_id),
            WorkbookCommand::Recalculate => Ok(CommandResult::Recalculated),
            WorkbookCommand::Batch { commands } => self.apply_batch(commands),
        }
    }

    fn set_cell_literal(
        &mut self,
        address: CellAddress,
        value: ScalarValue,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        self.cells
            .insert(address, OracleCellContent::Literal(value));
        Ok(CommandResult::CellLiteralSet { address })
    }

    fn set_cell_formula(
        &mut self,
        address: CellAddress,
        formula: &ParsedFormula,
        presentation: Option<LosslessFormulaSyntax>,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        let formula = bind_formula(formula, address, &self.sheets, &self.defined_names)?;
        let presentation = reconcile(&formula, presentation, &self.sheets, &self.defined_names);
        self.cells.insert(
            address,
            OracleCellContent::Formula {
                formula,
                presentation,
            },
        );
        Ok(CommandResult::CellFormulaSet { address })
    }

    fn clear_cell(&mut self, address: CellAddress) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        self.cells.remove(&address);
        Ok(CommandResult::CellCleared { address })
    }

    fn define_name(
        &mut self,
        name: DefinedNameName,
        scope: DefinedNameScope,
        target: CellAddress,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_scope_exists(scope)?;
        self.ensure_sheet_exists(target.sheet_id())?;
        self.ensure_unique_defined_name(&name, scope, None)?;
        let token = self
            .next_defined_name_token
            .ok_or(PrepareError::DefinedNameIdentityExhausted)?;
        let name_id =
            DefinedNameId::new(token).map_err(|_| PrepareError::DefinedNameIdentityExhausted)?;
        self.next_defined_name_token = token.checked_add(1);
        self.defined_names
            .push(DefinedName::new(name_id, name, scope, target));
        Ok(CommandResult::NameDefined { name_id })
    }

    fn rename_defined_name(
        &mut self,
        name_id: DefinedNameId,
        name: DefinedNameName,
    ) -> Result<CommandResult, PrepareError> {
        let scope = self
            .defined_names
            .iter()
            .find(|definition| definition.id() == name_id)
            .ok_or(PrepareError::UnknownDefinedName(name_id))?
            .scope();
        self.ensure_unique_defined_name(&name, scope, Some(name_id))?;
        let definition = self
            .defined_names
            .iter_mut()
            .find(|definition| definition.id() == name_id)
            .ok_or(PrepareError::UnknownDefinedName(name_id))?;
        *definition = DefinedName::new(name_id, name, scope, definition.target());
        self.refresh_defined_name_presentations(name_id);
        Ok(CommandResult::DefinedNameRenamed { name_id })
    }

    fn delete_defined_name(
        &mut self,
        name_id: DefinedNameId,
    ) -> Result<CommandResult, PrepareError> {
        let index = self
            .defined_names
            .iter()
            .position(|definition| definition.id() == name_id)
            .ok_or(PrepareError::UnknownDefinedName(name_id))?;
        self.defined_names.remove(index);
        self.refresh_defined_name_presentations(name_id);
        Ok(CommandResult::DefinedNameDeleted { name_id })
    }

    fn add_sheet(&mut self, name: SheetName) -> Result<CommandResult, PrepareError> {
        self.ensure_unique_name(&name, None)?;
        let token = self
            .next_sheet_token
            .ok_or(PrepareError::SheetIdentityExhausted)?;
        let sheet_id = SheetId::new(token).map_err(|_| PrepareError::SheetIdentityExhausted)?;
        self.sheets.push(Worksheet::new(sheet_id, name));
        self.next_sheet_token = token.checked_add(1);
        Ok(CommandResult::SheetAdded { sheet_id })
    }

    fn rename_sheet(
        &mut self,
        sheet_id: SheetId,
        name: SheetName,
    ) -> Result<CommandResult, PrepareError> {
        let index = self
            .sheets
            .iter()
            .position(|sheet| sheet.id() == sheet_id)
            .ok_or(PrepareError::UnknownSheet(sheet_id))?;
        let previous_display = self
            .sheets
            .get(index)
            .map(|sheet| sheet.name().display().to_owned())
            .ok_or(PrepareError::UnknownSheet(sheet_id))?;
        self.ensure_unique_name(&name, Some(sheet_id))?;
        let presentation_changed = previous_display != name.display();
        if let Some(sheet) = self.sheets.get_mut(index) {
            *sheet = Worksheet::new(sheet_id, name);
        }
        if presentation_changed {
            self.refresh_sheet_reference_presentations(sheet_id);
        }
        Ok(CommandResult::SheetRenamed { sheet_id })
    }

    fn delete_sheet(&mut self, sheet_id: SheetId) -> Result<CommandResult, PrepareError> {
        let index = self
            .sheets
            .iter()
            .position(|sheet| sheet.id() == sheet_id)
            .ok_or(PrepareError::UnknownSheet(sheet_id))?;
        if self.sheets.len() == 1 {
            return Err(PrepareError::CannotDeleteOnlySheet);
        }
        self.sheets.remove(index);
        self.cells
            .retain(|address, _| address.sheet_id() != sheet_id);
        let removed_names = self
            .defined_names
            .iter()
            .filter(|name| name.scope() == DefinedNameScope::Worksheet(sheet_id))
            .map(DefinedName::id)
            .collect::<Vec<_>>();
        self.defined_names
            .retain(|name| name.scope() != DefinedNameScope::Worksheet(sheet_id));
        self.refresh_sheet_reference_presentations(sheet_id);
        for name_id in removed_names {
            self.refresh_defined_name_presentations(name_id);
        }
        Ok(CommandResult::SheetDeleted { sheet_id })
    }

    fn apply_batch(
        &mut self,
        commands: Vec<WorkbookCommand>,
    ) -> Result<CommandResult, PrepareError> {
        let mut results = Vec::with_capacity(commands.len());
        for command in commands {
            if matches!(&command, WorkbookCommand::Batch { .. }) {
                discard_command_tree(command);
                return Err(PrepareError::NestedBatch);
            }
            results.push(self.apply_to_candidate(command)?);
        }
        Ok(CommandResult::Batch(results))
    }

    fn ensure_unique_name(
        &self,
        name: &SheetName,
        excluded_sheet: Option<SheetId>,
    ) -> Result<(), PrepareError> {
        let duplicate = self.sheets.iter().any(|sheet| {
            Some(sheet.id()) != excluded_sheet && sheet.name().lookup_key() == name.lookup_key()
        });
        if duplicate {
            Err(PrepareError::DuplicateSheetName(name.clone()))
        } else {
            Ok(())
        }
    }

    fn ensure_scope_exists(&self, scope: DefinedNameScope) -> Result<(), PrepareError> {
        match scope {
            DefinedNameScope::Workbook => Ok(()),
            DefinedNameScope::Worksheet(sheet_id) => self.ensure_sheet_exists(sheet_id),
        }
    }

    fn ensure_unique_defined_name(
        &self,
        name: &DefinedNameName,
        scope: DefinedNameScope,
        excluded_name: Option<DefinedNameId>,
    ) -> Result<(), PrepareError> {
        let duplicate = self.defined_names.iter().any(|definition| {
            Some(definition.id()) != excluded_name
                && definition.scope() == scope
                && definition.name().lookup_key() == name.lookup_key()
        });
        if duplicate {
            Err(PrepareError::DuplicateDefinedName {
                scope,
                name: name.clone(),
            })
        } else {
            Ok(())
        }
    }

    fn ensure_sheet_exists(&self, sheet_id: SheetId) -> Result<(), PrepareError> {
        self.sheets
            .iter()
            .any(|sheet| sheet.id() == sheet_id)
            .then_some(())
            .ok_or(PrepareError::UnknownSheet(sheet_id))
    }

    fn recalculate(&mut self, epoch: &CalculationEpoch) {
        let rebuild = recalculate(&self.sheets, &self.defined_names, &self.cells, epoch);
        self.calculated = rebuild.values;
        self.precedents = rebuild.precedents;
        self.dependents = rebuild.dependents;
    }

    fn refresh_sheet_reference_presentations(&mut self, sheet_id: SheetId) {
        let scoped_names = self
            .defined_names
            .iter()
            .filter(|definition| definition.scope() == DefinedNameScope::Worksheet(sheet_id))
            .map(DefinedName::id)
            .collect::<Vec<_>>();
        let affected = self
            .cells
            .iter()
            .filter_map(|(address, content)| {
                let (formula, _) = content.as_formula()?;
                (references_sheet(formula, sheet_id)
                    || scoped_names
                        .iter()
                        .any(|name_id| references_defined_name(formula, *name_id)))
                .then_some(*address)
            })
            .collect::<Vec<_>>();
        self.refresh_presentations(affected);
    }

    fn refresh_defined_name_presentations(&mut self, name_id: DefinedNameId) {
        let affected = self
            .cells
            .iter()
            .filter_map(|(address, content)| {
                let (formula, _) = content.as_formula()?;
                references_defined_name(formula, name_id).then_some(*address)
            })
            .collect::<Vec<_>>();
        self.refresh_presentations(affected);
    }

    fn refresh_presentations(&mut self, affected: Vec<CellAddress>) {
        for address in affected {
            let Some(formula) = self
                .cells
                .get(&address)
                .and_then(OracleCellContent::as_formula)
                .map(|(formula, _)| formula.clone())
            else {
                continue;
            };
            let replacement = reconcile(&formula, None, &self.sheets, &self.defined_names);
            if let Some(OracleCellContent::Formula { presentation, .. }) =
                self.cells.get_mut(&address)
            {
                *presentation = replacement;
            }
        }
    }
}

fn validate_command_boundary(command: WorkbookCommand) -> Result<WorkbookCommand, PrepareError> {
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

fn discard_command_tree(command: WorkbookCommand) {
    let mut pending = vec![command];
    while let Some(command) = pending.pop() {
        if let WorkbookCommand::Batch { mut commands } = command {
            pending.append(&mut commands);
        }
    }
}

/// Compatibility name for the oracle introduced with worksheet lifecycle.
pub type SheetLifecycleOracle = EagerWorkbookOracle;
