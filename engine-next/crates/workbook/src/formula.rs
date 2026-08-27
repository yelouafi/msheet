//! Formula entry resolution and workbook display-name services.

use std::sync::Arc;

use msheet_next_formula::{
    DeterministicFormulaPrinter, FormulaDefinedNameDisplay, FormulaDefinedNameScope,
    FormulaDisplayNames, FormulaEnvironment, FormulaFunctionEnvironment, FormulaFunctionId,
    FormulaLookupName, FormulaNameEnvironment, FormulaResolver, LosslessFormulaSyntax,
    ParsedFormula, ReferenceKernelEnvironment, ReferenceKernelFormulaValidator, function_name,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SheetId};

use crate::{CanonicalWorkbook, CellContent, DefinedNameScope, PrepareError};

/// Draft-local reuse pool for immutable stored formulas.
///
/// The pool is seeded from the canonical base and discarded after one command
/// preparation. It is therefore not semantic state: an equivalent formula
/// remains equivalent whether this pool reuses an existing representation or
/// allocates a new one. Reused cells share only one immutable whole-formula
/// allocation; every formula tree retains exclusively owned AST nodes, and
/// every cell retains its own address and presentation.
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
    presentation: Option<LosslessFormulaSyntax>,
    address: CellAddress,
    canonical: &CanonicalWorkbook,
    interner: &mut FormulaInterner,
) -> Result<CellContent, PrepareError> {
    ReferenceKernelFormulaValidator::validate_parsed(formula)
        .map_err(PrepareError::UnsupportedFormula)?;
    let formula = FormulaResolver::resolve(formula, address, canonical)
        .map_err(PrepareError::FormulaResolution)?;
    let formula = interner.intern(formula);
    let presentation = if formula.has_broken_sheet_reference() {
        None
    } else {
        presentation
    };
    let presentation = DeterministicFormulaPrinter::reconcile(&formula, presentation, canonical);
    Ok(CellContent::Formula {
        formula,
        presentation,
    })
}

pub(crate) fn refresh_defined_name_presentations(
    canonical: &mut CanonicalWorkbook,
    name_id: DefinedNameId,
) {
    let affected = canonical
        .sheets()
        .iter()
        .flat_map(|sheet| {
            sheet
                .cells()
                .iter()
                .filter_map(move |(coordinate, content)| {
                    let (formula, _) = content.as_formula()?;
                    formula
                        .references_defined_name(name_id)
                        .then_some(CellAddress::new(sheet.id(), *coordinate))
                })
        })
        .collect::<Vec<_>>();
    refresh_presentations(canonical, affected);
}

pub(crate) fn refresh_sheet_reference_presentations(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
) {
    let scoped_names = canonical
        .defined_names()
        .iter()
        .filter(|name| name.scope() == DefinedNameScope::Worksheet(sheet_id))
        .map(crate::DefinedName::id)
        .collect::<Vec<_>>();
    let affected = canonical
        .sheets()
        .iter()
        .flat_map(|sheet| {
            let scoped_names = &scoped_names;
            sheet
                .cells()
                .iter()
                .filter_map(move |(coordinate, content)| {
                    let (formula, _) = content.as_formula()?;
                    (formula.references_sheet(sheet_id)
                        || scoped_names
                            .iter()
                            .any(|name_id| formula.references_defined_name(*name_id)))
                    .then_some(CellAddress::new(sheet.id(), *coordinate))
                })
        })
        .collect::<Vec<_>>();
    refresh_presentations(canonical, affected);
}

fn refresh_presentations(canonical: &mut CanonicalWorkbook, affected: Vec<CellAddress>) {
    for address in affected {
        let Some(formula) = canonical
            .cell(address)
            .and_then(CellContent::as_formula)
            .map(|(formula, _)| formula.clone())
        else {
            continue;
        };
        let presentation = DeterministicFormulaPrinter::reconcile(&formula, None, canonical);
        let replaced = canonical
            .sheet_mut(address.sheet_id())
            .is_some_and(|sheet| {
                sheet.replace_formula_presentation(address.coordinate(), presentation)
            });
        debug_assert!(replaced, "collected formula address must remain valid");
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

    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<CellAddress> {
        self.defined_name(name_id).map(crate::DefinedName::target)
    }

    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<CellAddress> {
        self.resolve_worksheet_name(sheet_id, name)
            .or_else(|| self.resolve_workbook_name(name))
            .map(crate::DefinedName::target)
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
