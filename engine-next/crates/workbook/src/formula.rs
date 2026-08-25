//! Canonical formula cell preparation and workbook display-name services.

use msheet_next_formula::{
    BindingEnvironment, CanonicalFormula, DeterministicFormulaPrinter, DirectCellFormulaValidator,
    FormulaBinder, FormulaDisplayNames, FormulaFunctionId, FormulaLookupName,
    LosslessFormulaSyntax,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SheetId};

use crate::{CanonicalWorkbook, CellContent, PrepareError};

pub(crate) fn prepare_formula(
    formula: &CanonicalFormula,
    presentation: Option<LosslessFormulaSyntax>,
    address: CellAddress,
    canonical: &CanonicalWorkbook,
) -> Result<CellContent, PrepareError> {
    DirectCellFormulaValidator::validate_canonical(formula)
        .map_err(PrepareError::UnsupportedFormula)?;
    let formula = FormulaBinder::validate_canonical(formula, address, canonical)
        .map_err(PrepareError::CanonicalFormulaValidation)?;
    let presentation = DeterministicFormulaPrinter::reconcile(&formula, presentation, canonical);
    Ok(CellContent::Formula {
        canonical: formula,
        presentation,
    })
}

impl BindingEnvironment for CanonicalWorkbook {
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

impl FormulaDisplayNames for CanonicalWorkbook {
    fn sheet_name(&self, sheet_id: SheetId) -> Option<String> {
        self.sheet(sheet_id)
            .map(|sheet| sheet.name().display().to_owned())
    }

    fn defined_name(&self, _name_id: DefinedNameId) -> Option<String> {
        None
    }

    fn function_name(&self, _function_id: FormulaFunctionId) -> Option<String> {
        None
    }
}
