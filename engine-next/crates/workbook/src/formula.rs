//! Formula entry resolution and workbook display-name services.

use msheet_next_formula::{
    DeterministicFormulaPrinter, DirectCellFormulaValidator, FormulaDisplayNames,
    FormulaEnvironment, FormulaFunctionId, FormulaLookupName, FormulaResolver,
    LosslessFormulaSyntax, ParsedFormula,
};
use msheet_next_semantics::{CellAddress, DefinedNameId, SheetId};

use crate::{CanonicalWorkbook, CellContent, PrepareError};

pub(crate) fn prepare_formula(
    formula: &ParsedFormula,
    presentation: Option<LosslessFormulaSyntax>,
    address: CellAddress,
    canonical: &CanonicalWorkbook,
) -> Result<CellContent, PrepareError> {
    DirectCellFormulaValidator::validate_parsed(formula)
        .map_err(PrepareError::UnsupportedFormula)?;
    let formula = FormulaResolver::resolve_direct_cells(formula, address, canonical)
        .map_err(PrepareError::FormulaResolution)?;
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

pub(crate) fn refresh_sheet_reference_presentations(
    canonical: &mut CanonicalWorkbook,
    sheet_id: SheetId,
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
                        .references_sheet(sheet_id)
                        .then_some(CellAddress::new(sheet.id(), *coordinate))
                })
        })
        .collect::<Vec<_>>();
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
