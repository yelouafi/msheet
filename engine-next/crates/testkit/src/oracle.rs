//! Deliberately simple eager workbook reference implementation.

use std::collections::BTreeMap;

use msheet_next_formula::{
    DeterministicFormulaPrinter, DirectCellFormulaValidator, FormulaDisplayNames,
    FormulaEnvironment, FormulaFunctionId, FormulaLookupName, FormulaResolver,
    LosslessFormulaSyntax, ParsedFormula,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, ScalarValue, SheetId};
use msheet_next_workbook::{
    CellContent, CommandResult, EngineCreationError, PrepareError, SheetName, WorkbookCommand,
    Worksheet,
};

use crate::oracle_calculation::recalculate;

/// Eager reference model for validating worksheet, literal, and formula commands.
#[derive(Clone, Debug)]
pub struct EagerWorkbookOracle {
    sheets: Vec<Worksheet>,
    cells: BTreeMap<CellAddress, CellContent>,
    calculated: BTreeMap<CellAddress, ScalarValue>,
    next_sheet_token: Option<u128>,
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
            calculated: BTreeMap::new(),
            next_sheet_token: Some(next_sheet_token),
        })
    }

    /// Applies one command eagerly and atomically.
    ///
    /// # Errors
    ///
    /// Returns the same semantic precondition categories as the production
    /// command boundary. The oracle remains unchanged on failure.
    pub fn apply(&mut self, command: WorkbookCommand) -> Result<CommandResult, PrepareError> {
        let mut candidate = self.clone();
        let result = candidate.apply_to_candidate(command)?;
        candidate.recalculate();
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
            WorkbookCommand::AddSheet { name } => self.add_sheet(name),
            WorkbookCommand::RenameSheet { sheet_id, name } => self.rename_sheet(sheet_id, name),
            WorkbookCommand::DeleteSheet { sheet_id } => self.delete_sheet(sheet_id),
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
        DirectCellFormulaValidator::validate_parsed(formula)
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
        self.refresh_sheet_reference_presentations(sheet_id);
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

    fn ensure_sheet_exists(&self, sheet_id: SheetId) -> Result<(), PrepareError> {
        self.sheets
            .iter()
            .any(|sheet| sheet.id() == sheet_id)
            .then_some(())
            .ok_or(PrepareError::UnknownSheet(sheet_id))
    }

    fn recalculate(&mut self) {
        self.calculated = recalculate(&self.sheets, &self.cells);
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

    fn contains_defined_name(&self, _name_id: DefinedNameId) -> bool {
        false
    }

    fn resolve_workbook_name(&self, _name: &FormulaLookupName) -> Option<DefinedNameId> {
        None
    }

    fn resolve_worksheet_name(
        &self,
        _sheet_id: SheetId,
        _name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        None
    }

    fn contains_function(&self, _function_id: FormulaFunctionId) -> bool {
        false
    }
}

impl FormulaDisplayNames for EagerWorkbookOracle {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        self.sheets
            .iter()
            .find(|sheet| sheet.id() == sheet_id)
            .map(|sheet| sheet.name().display().to_owned())
    }

    fn defined_name(&self, _name_id: DefinedNameId) -> Option<String> {
        None
    }

    fn function_name(&self, _function_id: FormulaFunctionId) -> Option<String> {
        None
    }
}

/// Compatibility name for the oracle introduced with worksheet lifecycle.
pub type SheetLifecycleOracle = EagerWorkbookOracle;
