//! Formula entry resolution and workbook display-name services.

use std::sync::Arc;

use msheet_next_formula::{
    DeterministicFormulaPrinter, FormulaDefinedNameDisplay, FormulaDefinedNameScope,
    FormulaDefinedNameTarget, FormulaDisplayNames, FormulaEnvironment, FormulaFunctionEnvironment,
    FormulaFunctionId, FormulaLookupName, FormulaNameEnvironment, FormulaResolver, ParsedFormula,
    ReferenceKernelEnvironment, ReferenceKernelFormulaValidator, function_name,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SheetId};

use crate::{CanonicalWorkbook, CellContent, DefinedNameScope, DefinedNameTarget, PrepareError};

/// Draft-local reuse pool for immutable stored formulas.
///
/// The pool is seeded from the canonical base and discarded after one command
/// preparation. It is therefore not semantic state: an equivalent formula
/// remains equivalent whether this pool reuses an existing representation or
/// allocates a new one. Reused cells share only one immutable whole-formula
/// allocation; every formula tree retains exclusively owned AST nodes, and
/// every cell retains its own address.
#[derive(Default)]
pub(crate) struct FormulaInterner {
    formulas: Vec<Arc<msheet_next_formula::Formula>>,
}

impl FormulaInterner {
    pub(crate) fn from_canonical(canonical: &CanonicalWorkbook) -> Self {
        let mut interner = Self::default();
        for formula in canonical
            .sheets()
            .iter()
            .flat_map(|sheet| sheet.cells().values())
            .filter_map(CellContent::formula_storage)
        {
            interner.seed(Arc::clone(formula));
        }
        interner
    }

    pub(crate) fn intern(
        &mut self,
        formula: msheet_next_formula::Formula,
    ) -> Arc<msheet_next_formula::Formula> {
        if let Some(existing) = self
            .formulas
            .iter()
            .find(|existing| existing.as_ref() == &formula)
        {
            return Arc::clone(existing);
        }
        let formula = Arc::new(formula);
        self.formulas.push(Arc::clone(&formula));
        formula
    }

    fn seed(&mut self, formula: Arc<msheet_next_formula::Formula>) {
        if self
            .formulas
            .iter()
            .all(|existing| existing.as_ref() != formula.as_ref())
        {
            self.formulas.push(formula);
        }
    }
}

pub(crate) fn prepare_formula(
    formula: &ParsedFormula,
    address: CellAddress,
    canonical: &CanonicalWorkbook,
    interner: &mut FormulaInterner,
) -> Result<CellContent, PrepareError> {
    ReferenceKernelFormulaValidator::validate_parsed(formula)
        .map_err(PrepareError::UnsupportedFormula)?;
    let formula = FormulaResolver::resolve(formula, address, canonical)
        .map_err(PrepareError::FormulaResolution)?;
    let formula = interner.intern(formula);
    Ok(CellContent::Formula { formula })
}

impl CanonicalWorkbook {
    /// Renders a formula's current deterministic text on demand.
    ///
    /// The result is derived from durable formula meaning and this exact
    /// workbook snapshot's current sheet, defined-name, and function display
    /// names. Formula text is not stored in canonical cells.
    #[must_use]
    pub fn formula_text(&self, address: CellAddress) -> Option<String> {
        let formula = self.cell(address)?.as_formula()?;
        Some(DeterministicFormulaPrinter::print(formula, self))
    }
}

impl FormulaEnvironment for CanonicalWorkbook {
    fn semantic_contract(&self) -> msheet_next_semantics::SemanticContractVersion {
        self.settings().contract()
    }

    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheet(sheet_id).is_some()
    }

    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId> {
        self.sheets()
            .iter()
            .find(|sheet| sheet.name().lookup_key() == name)
            .map(crate::Worksheet::id)
    }
}

impl FormulaNameEnvironment for CanonicalWorkbook {
    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId> {
        self.resolve_workbook_name(name).map(crate::DefinedName::id)
    }

    fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<DefinedNameId> {
        self.resolve_worksheet_name(sheet_id, name)
            .map(crate::DefinedName::id)
    }
}

impl FormulaFunctionEnvironment for CanonicalWorkbook {
    fn contains_function(&self, function_id: FormulaFunctionId) -> bool {
        function_id == FormulaFunctionId::RAND
    }
}

impl ReferenceKernelEnvironment for CanonicalWorkbook {
    fn contains_sheet(&self, sheet_id: SheetId) -> bool {
        self.sheet(sheet_id).is_some()
    }

    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameTarget> {
        self.defined_name(name_id)
            .map(crate::DefinedName::target)
            .map(map_defined_name_target)
    }

    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<FormulaDefinedNameTarget> {
        self.resolve_worksheet_name(sheet_id, name)
            .or_else(|| self.resolve_workbook_name(name))
            .map(crate::DefinedName::target)
            .map(map_defined_name_target)
    }
}

const fn map_defined_name_target(target: DefinedNameTarget) -> FormulaDefinedNameTarget {
    match target {
        DefinedNameTarget::Cell(address) => FormulaDefinedNameTarget::Cell(address),
        DefinedNameTarget::DeletedCell => FormulaDefinedNameTarget::DeletedCell,
    }
}

impl FormulaDisplayNames for CanonicalWorkbook {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        self.sheet(sheet_id)
            .map(|sheet| sheet.name().display().to_owned())
    }

    fn defined_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameDisplay> {
        self.defined_name(name_id).map(|name| {
            let scope = match name.scope() {
                DefinedNameScope::Workbook => FormulaDefinedNameScope::Workbook,
                DefinedNameScope::Worksheet(sheet_id) => {
                    FormulaDefinedNameScope::Worksheet(sheet_id)
                }
            };
            FormulaDefinedNameDisplay::new(name.name().display(), scope)
        })
    }

    fn function_name(&self, function_id: FormulaFunctionId) -> Option<String> {
        function_name(function_id).map(str::to_owned)
    }
}
