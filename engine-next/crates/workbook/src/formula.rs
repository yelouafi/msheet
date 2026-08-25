//! Workbook-bound formula command input and canonical cell preparation.

use msheet_next_formula::{
    BindingEnvironment, CanonicalFormula, DeterministicFormulaPrinter, DirectCellFormulaValidator,
    FormulaBinder, FormulaDisplayNames, FormulaFunctionId, FormulaLookupName, FormulaPlacement,
    LosslessFormulaSyntax, UnboundFormula,
};
use msheet_next_semantics::{DefinedNameId, SheetId};

use crate::{CanonicalWorkbook, CellContent, PrepareError};

/// Locale-neutral semantic input accepted by [`crate::WorkbookCommand::SetCellFormula`].
#[derive(Clone, Debug, PartialEq)]
pub enum FormulaCommandInput {
    /// Formula meaning that still requires workbook binding.
    Unbound {
        /// Locale-neutral occurrence-preserving formula tree.
        formula: UnboundFormula,
        /// Validated lossless syntax supplied by the authoring boundary.
        presentation: Option<LosslessFormulaSyntax>,
    },
    /// Direct durable formula meaning supplied by a semantic client or loader.
    Canonical {
        /// Canonical formula tree that still requires runtime validation.
        formula: CanonicalFormula,
        /// Optional validated lossless presentation for this exact tree.
        presentation: Option<LosslessFormulaSyntax>,
    },
}

impl FormulaCommandInput {
    /// Constructs an unbound input and optional retained presentation.
    #[must_use]
    pub const fn unbound(
        formula: UnboundFormula,
        presentation: Option<LosslessFormulaSyntax>,
    ) -> Self {
        Self::Unbound {
            formula,
            presentation,
        }
    }

    /// Constructs direct canonical input and optional retained presentation.
    #[must_use]
    pub const fn canonical(
        formula: CanonicalFormula,
        presentation: Option<LosslessFormulaSyntax>,
    ) -> Self {
        Self::Canonical {
            formula,
            presentation,
        }
    }
}

pub(crate) fn prepare_formula(
    input: FormulaCommandInput,
    placement: FormulaPlacement,
    canonical: &CanonicalWorkbook,
) -> Result<CellContent, PrepareError> {
    let (formula, presentation) = match input {
        FormulaCommandInput::Unbound {
            formula,
            presentation,
        } => {
            DirectCellFormulaValidator::validate_unbound(&formula)
                .map_err(PrepareError::UnsupportedFormula)?;
            let formula = FormulaBinder::bind(&formula, placement, canonical)
                .map_err(PrepareError::FormulaBinding)?;
            (formula, presentation)
        }
        FormulaCommandInput::Canonical {
            formula,
            presentation,
        } => {
            DirectCellFormulaValidator::validate_canonical(&formula)
                .map_err(PrepareError::UnsupportedFormula)?;
            let formula = FormulaBinder::validate_canonical(&formula, placement, canonical)
                .map_err(PrepareError::CanonicalFormulaValidation)?;
            (formula, presentation)
        }
    };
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
