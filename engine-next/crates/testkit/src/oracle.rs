//! Deliberately simple eager workbook reference implementation.

use std::collections::BTreeMap;

use msheet_next_formula::{
    DeterministicFormulaPrinter, FormulaDisplayNames, FormulaEnvironment,
    FormulaFunctionEnvironment, FormulaFunctionId, FormulaLookupName, FormulaNameEnvironment,
    FormulaResolver, LosslessFormulaSyntax, ParsedFormula, ReferenceKernelEnvironment,
    ReferenceKernelFormulaValidator, function_name,
};
use msheet_next_semantics::{CalculationEpoch, CellAddress, DefinedNameId, ScalarValue, SheetId};
use msheet_next_workbook::{
    CellContent, CommandResult, DefinedName, DefinedNameName, DefinedNameScope,
    EngineCreationError, PrepareError, SheetName, WorkbookCommand, Worksheet,
};

use crate::oracle_calculation::recalculate;

/// Eager reference model for validating worksheet, literal, and formula commands.
#[derive(Clone, Debug)]
pub struct EagerWorkbookOracle {
    sheets: Vec<Worksheet>,
    cells: BTreeMap<CellAddress, CellContent>,
    defined_names: Vec<DefinedName>,
    calculated: BTreeMap<CellAddress, ScalarValue>,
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
        self.content(address).and_then(CellContent::as_literal)
    }

    /// Returns authored canonical content at an address.
    #[must_use]
    pub fn content(&self, address: CellAddress) -> Option<&CellContent> {
        self.cells.get(&address)
    }

    /// Returns all authored cell content in deterministic address order.
    #[must_use]
    pub const fn cells(&self) -> &BTreeMap<CellAddress, CellContent> {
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
        self.cells.insert(address, CellContent::Literal(value));
        Ok(CommandResult::CellLiteralSet { address })
    }

    fn set_cell_formula(
        &mut self,
        address: CellAddress,
        formula: &ParsedFormula,
        presentation: Option<LosslessFormulaSyntax>,
    ) -> Result<CommandResult, PrepareError> {
        self.ensure_sheet_exists(address.sheet_id())?;
        ReferenceKernelFormulaValidator::validate_parsed(formula)
            .map_err(PrepareError::UnsupportedFormula)?;
        let formula = FormulaResolver::resolve(formula, address, self)
            .map_err(PrepareError::FormulaResolution)?;
        let presentation = if formula.has_broken_sheet_reference() {
            None
        } else {
            presentation
        };
        let presentation = DeterministicFormulaPrinter::reconcile(&formula, presentation, self);
        self.cells.insert(
            address,
            CellContent::Formula {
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
        self.calculated = recalculate(&self.sheets, &self.defined_names, &self.cells, epoch);
    }

    fn refresh_sheet_reference_presentations(&mut self, sheet_id: SheetId) {
        let affected = self
            .cells
            .iter()
            .filter_map(|(address, content)| {
                let (formula, _) = content.as_formula()?;
                formula.references_sheet(sheet_id).then_some(*address)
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
                formula.references_defined_name(name_id).then_some(*address)
            })
            .collect::<Vec<_>>();
        self.refresh_presentations(affected);
    }

    fn refresh_presentations(&mut self, affected: Vec<CellAddress>) {
        for address in affected {
            let Some(formula) = self
                .cells
                .get(&address)
                .and_then(CellContent::as_formula)
                .map(|(formula, _)| formula.clone())
            else {
                continue;
            };
            let replacement = DeterministicFormulaPrinter::reconcile(&formula, None, self);
            if let Some(CellContent::Formula { presentation, .. }) = self.cells.get_mut(&address) {
                *presentation = replacement;
            }
        }
    }
}

impl FormulaEnvironment for EagerWorkbookOracle {
    fn semantic_contract(&self) -> msheet_next_semantics::SemanticContractVersion {
        msheet_next_semantics::SemanticContractVersion::MsheetFormulaV1
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheets.iter().any(|sheet| sheet.id() == sheet_id)
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        self.sheets
            .iter()
            .find(|sheet| sheet.name().lookup_key() == name)
            .map(Worksheet::id)
    }
}

impl FormulaNameEnvironment for EagerWorkbookOracle {
    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId> {
        self.defined_names
            .iter()
            .find(|definition| {
                definition.scope() == DefinedNameScope::Workbook
                    && definition.name().lookup_key() == name
            })
            .map(DefinedName::id)
    }

    fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        self.defined_names
            .iter()
            .find(|definition| {
                definition.scope() == DefinedNameScope::Worksheet(sheet_id)
                    && definition.name().lookup_key() == name
            })
            .map(DefinedName::id)
    }
}

impl FormulaFunctionEnvironment for EagerWorkbookOracle {
    fn contains_function(&self, function_id: FormulaFunctionId) -> bool {
        function_id == FormulaFunctionId::RAND
    }
}

impl ReferenceKernelEnvironment for EagerWorkbookOracle {
    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheets.iter().any(|sheet| sheet.id() == sheet_id)
    }

    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<CellAddress> {
        self.defined_names
            .iter()
            .find(|definition| definition.id() == name_id)
            .map(DefinedName::target)
    }

    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<CellAddress> {
        self.defined_names
            .iter()
            .find(|definition| {
                definition.scope() == DefinedNameScope::Worksheet(sheet_id)
                    && definition.name().lookup_key() == name
            })
            .or_else(|| {
                self.defined_names.iter().find(|definition| {
                    definition.scope() == DefinedNameScope::Workbook
                        && definition.name().lookup_key() == name
                })
            })
            .map(DefinedName::target)
    }
}

impl FormulaDisplayNames for EagerWorkbookOracle {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        self.sheets
            .iter()
            .find(|sheet| sheet.id() == sheet_id)
            .map(|sheet| sheet.name().display().to_owned())
    }

    fn defined_name(&self, name_id: DefinedNameId) -> Option<String> {
        self.defined_names
            .iter()
            .find(|definition| definition.id() == name_id)
            .map(|definition| definition.name().display().to_owned())
    }

    fn function_name(&self, function_id: FormulaFunctionId) -> Option<String> {
        function_name(function_id).map(str::to_owned)
    }
}

/// Compatibility name for the oracle introduced with worksheet lifecycle.
pub type SheetLifecycleOracle = EagerWorkbookOracle;
