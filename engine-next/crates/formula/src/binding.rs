//! Workbook-facing formula binding and direct-canonical validation.

use std::fmt;

use msheet_next_semantics::{DefinedNameId, SemanticContractVersion, SheetId};

use crate::{
    CanonicalCellReference, CanonicalFormula, CanonicalNameReference, CanonicalNameScope,
    CanonicalReference, CanonicalSheetReference, FormulaFunctionId, FormulaLookupName,
    FormulaNodeId, FormulaPlacement, UnboundFormula, UnboundNameReference, UnboundReference,
    UnboundSheetReference,
};

/// Narrow workbook lookup boundary required for formula binding.
pub trait BindingEnvironment {
    /// Returns the exact semantic contract of the captured workbook version.
    fn semantic_contract(&self) -> SemanticContractVersion;

    /// Returns whether a stable sheet identity belongs to the captured version.
    fn contains_sheet(&self, sheet_id: SheetId) -> bool;

    /// Resolves a normalized explicit sheet lookup.
    fn resolve_sheet(&self, name: &FormulaLookupName) -> Option<SheetId>;

    /// Returns whether a stable defined-name identity belongs to the version.
    fn contains_defined_name(&self, name_id: DefinedNameId) -> bool;

    /// Resolves an explicit workbook-scoped name lookup.
    fn resolve_workbook_name(&self, name: &FormulaLookupName) -> Option<DefinedNameId>;

    /// Resolves an explicit worksheet-scoped name lookup.
    fn resolve_worksheet_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<DefinedNameId>;

    /// Returns whether the captured function registry contains an identity.
    fn contains_function(&self, function_id: FormulaFunctionId) -> bool;
}

/// Failure to bind an unbound formula against a captured workbook version.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaBindingError {
    /// Input and workbook use different semantic contracts.
    SemanticContractMismatch {
        /// Contract declared by the input formula.
        formula: SemanticContractVersion,
        /// Contract of the captured workbook version.
        workbook: SemanticContractVersion,
    },
    /// The formula placement sheet does not belong to the captured version.
    UnknownPlacementSheet(SheetId),
    /// A function identity is absent from the captured registry.
    UnknownFunction {
        /// Node containing the invocation.
        node: FormulaNodeId,
        /// Missing stable function identity.
        function_id: FormulaFunctionId,
    },
}

impl fmt::Display for FormulaBindingError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "formula binding failed: {self:?}")
    }
}

impl std::error::Error for FormulaBindingError {}

/// Failure to validate direct canonical formula input.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CanonicalValidationError {
    /// Input and workbook use different semantic contracts.
    SemanticContractMismatch {
        /// Contract declared by the formula.
        formula: SemanticContractVersion,
        /// Contract of the captured workbook version.
        workbook: SemanticContractVersion,
    },
    /// The formula placement sheet does not belong to the captured version.
    UnknownPlacementSheet(SheetId),
    /// A stable sheet target does not belong to the captured version.
    UnknownSheet {
        /// Node containing the reference.
        node: FormulaNodeId,
        /// Foreign or stale sheet identity.
        sheet_id: SheetId,
    },
    /// A stable defined-name target does not belong to the captured version.
    UnknownDefinedName {
        /// Node containing the reference.
        node: FormulaNodeId,
        /// Foreign or stale defined-name identity.
        name_id: DefinedNameId,
    },
    /// A function identity is absent from the captured registry.
    UnknownFunction {
        /// Node containing the invocation.
        node: FormulaNodeId,
        /// Missing stable function identity.
        function_id: FormulaFunctionId,
    },
}

impl fmt::Display for CanonicalValidationError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "canonical formula validation failed: {self:?}")
    }
}

impl std::error::Error for CanonicalValidationError {}

/// Stateless service that binds and validates formula command inputs.
#[derive(Clone, Copy, Debug, Default)]
pub struct FormulaBinder;

impl FormulaBinder {
    /// Binds locale-neutral input against one captured workbook and placement.
    ///
    /// Missing explicit targets become durable unresolved lookup descriptors.
    /// Contextual references remain contextual. Binding preserves occurrence
    /// IDs and tree shape so validated presentation correspondence can transfer
    /// without reparsing source.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaBindingError`] for a contract mismatch, foreign
    /// placement, or unknown function.
    pub fn bind(
        formula: &UnboundFormula,
        placement: FormulaPlacement,
        environment: &impl BindingEnvironment,
    ) -> Result<CanonicalFormula, FormulaBindingError> {
        validate_binding_context(formula, placement, environment)?;
        formula.try_map_targets(
            &mut |_node_id, reference| Ok(bind_reference(reference, environment)),
            &mut |node_id, function_id| validate_function(node_id, function_id, environment),
        )
    }
}

fn validate_binding_context(
    formula: &UnboundFormula,
    placement: FormulaPlacement,
    environment: &impl BindingEnvironment,
) -> Result<(), FormulaBindingError> {
    if formula.semantic_contract() != environment.semantic_contract() {
        return Err(FormulaBindingError::SemanticContractMismatch {
            formula: formula.semantic_contract(),
            workbook: environment.semantic_contract(),
        });
    }
    if !environment.contains_sheet(placement.sheet_id()) {
        return Err(FormulaBindingError::UnknownPlacementSheet(
            placement.sheet_id(),
        ));
    }
    Ok(())
}

fn validate_function(
    node_id: FormulaNodeId,
    function_id: FormulaFunctionId,
    environment: &impl BindingEnvironment,
) -> Result<(), FormulaBindingError> {
    if environment.contains_function(function_id) {
        Ok(())
    } else {
        Err(FormulaBindingError::UnknownFunction {
            node: node_id,
            function_id,
        })
    }
}

fn bind_reference(
    reference: &UnboundReference,
    environment: &impl BindingEnvironment,
) -> CanonicalReference {
    match reference {
        UnboundReference::Cell(cell) => CanonicalReference::Cell(CanonicalCellReference::new(
            bind_sheet(cell.sheet(), environment),
            cell.row(),
            cell.column(),
        )),
        UnboundReference::Name(name) => CanonicalReference::Name(bind_name(name, environment)),
    }
}

fn bind_sheet(
    sheet: &UnboundSheetReference,
    environment: &impl BindingEnvironment,
) -> CanonicalSheetReference {
    match sheet {
        UnboundSheetReference::Current => CanonicalSheetReference::Current,
        UnboundSheetReference::Named(name) => environment.resolve_sheet(name).map_or_else(
            || CanonicalSheetReference::Unresolved(name.clone()),
            CanonicalSheetReference::Explicit,
        ),
    }
}

fn bind_name(
    name: &UnboundNameReference,
    environment: &impl BindingEnvironment,
) -> CanonicalNameReference {
    match name {
        UnboundNameReference::Contextual(name) => CanonicalNameReference::Contextual(name.clone()),
        UnboundNameReference::WorkbookQualified(name) => {
            environment.resolve_workbook_name(name).map_or_else(
                || CanonicalNameReference::Unresolved {
                    scope: CanonicalNameScope::Workbook,
                    name: name.clone(),
                },
                CanonicalNameReference::Explicit,
            )
        }
        UnboundNameReference::WorksheetQualified { sheet, name } => {
            bind_worksheet_name(sheet, name, environment)
        }
    }
}

fn bind_worksheet_name(
    sheet: &FormulaLookupName,
    name: &FormulaLookupName,
    environment: &impl BindingEnvironment,
) -> CanonicalNameReference {
    let Some(sheet_id) = environment.resolve_sheet(sheet) else {
        return CanonicalNameReference::Unresolved {
            scope: CanonicalNameScope::Worksheet(CanonicalSheetReference::Unresolved(
                sheet.clone(),
            )),
            name: name.clone(),
        };
    };
    environment
        .resolve_worksheet_name(sheet_id, name)
        .map_or_else(
            || CanonicalNameReference::Unresolved {
                scope: CanonicalNameScope::Worksheet(CanonicalSheetReference::Explicit(sheet_id)),
                name: name.clone(),
            },
            CanonicalNameReference::Explicit,
        )
}
