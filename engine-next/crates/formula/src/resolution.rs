//! One-time workbook name resolution for parsed formulas.

use std::fmt;

use msheet_next_semantics::{CellAddress, DefinedNameId, SemanticContractVersion, SheetId};

use crate::{
    Formula, FormulaCellReference, FormulaFunctionId, FormulaLookupName, FormulaNameReference,
    FormulaNameScope, FormulaNodeId, FormulaReference, FormulaSheetReference, ParsedFormula,
    ParsedNameReference, ParsedReference, ParsedSheetReference,
};

/// Narrow workbook lookup boundary required when a formula enters a workbook.
pub trait FormulaEnvironment {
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

/// Failure to resolve a parsed formula against a candidate workbook.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaResolutionError {
    /// Input and workbook use different semantic contracts.
    SemanticContractMismatch {
        /// Contract declared by the input formula.
        formula: SemanticContractVersion,
        /// Contract of the captured workbook version.
        workbook: SemanticContractVersion,
    },
    /// The formula address sheet does not belong to the captured version.
    UnknownFormulaSheet(SheetId),
    /// A function identity is absent from the captured registry.
    UnknownFunction {
        /// Node containing the invocation.
        node: FormulaNodeId,
        /// Missing stable function identity.
        function_id: FormulaFunctionId,
    },
}

impl fmt::Display for FormulaResolutionError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "formula resolution failed: {self:?}")
    }
}

impl std::error::Error for FormulaResolutionError {}

/// Stateless service that resolves parsed formula command inputs once.
#[derive(Clone, Copy, Debug, Default)]
pub struct FormulaResolver;

impl FormulaResolver {
    /// Resolves locale-neutral input against one candidate workbook and address.
    ///
    /// Missing explicit sheet targets become permanently broken references.
    /// Contextual references remain contextual. Resolution preserves occurrence
    /// IDs and tree shape so validated presentation correspondence can transfer
    /// without reparsing source.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaResolutionError`] for a contract mismatch, foreign
    /// formula address, or unknown function.
    pub fn resolve(
        formula: &ParsedFormula,
        address: CellAddress,
        environment: &impl FormulaEnvironment,
    ) -> Result<Formula, FormulaResolutionError> {
        validate_resolution_context(formula, address, environment)?;
        formula.try_map_targets(
            &mut |_node_id, reference| Ok(resolve_reference(reference, environment)),
            &mut |node_id, function_id| validate_function(node_id, function_id, environment),
        )
    }
}

fn validate_resolution_context(
    formula: &ParsedFormula,
    address: CellAddress,
    environment: &impl FormulaEnvironment,
) -> Result<(), FormulaResolutionError> {
    if formula.semantic_contract() != environment.semantic_contract() {
        return Err(FormulaResolutionError::SemanticContractMismatch {
            formula: formula.semantic_contract(),
            workbook: environment.semantic_contract(),
        });
    }
    if !environment.contains_sheet(address.sheet_id()) {
        return Err(FormulaResolutionError::UnknownFormulaSheet(
            address.sheet_id(),
        ));
    }
    Ok(())
}

fn validate_function(
    node_id: FormulaNodeId,
    function_id: FormulaFunctionId,
    environment: &impl FormulaEnvironment,
) -> Result<(), FormulaResolutionError> {
    if environment.contains_function(function_id) {
        Ok(())
    } else {
        Err(FormulaResolutionError::UnknownFunction {
            node: node_id,
            function_id,
        })
    }
}

fn resolve_reference(
    reference: &ParsedReference,
    environment: &impl FormulaEnvironment,
) -> FormulaReference {
    match reference {
        ParsedReference::Cell(cell) => FormulaReference::Cell(FormulaCellReference::new(
            resolve_sheet_reference(cell.sheet(), environment),
            cell.row(),
            cell.column(),
        )),
        ParsedReference::Name(name) => {
            FormulaReference::Name(resolve_name_reference(name, environment))
        }
    }
}

fn resolve_sheet_reference(
    sheet: &ParsedSheetReference,
    environment: &impl FormulaEnvironment,
) -> FormulaSheetReference {
    match sheet {
        ParsedSheetReference::Current => FormulaSheetReference::Current,
        ParsedSheetReference::Named(name) => environment.resolve_sheet(name).map_or_else(
            || FormulaSheetReference::Broken,
            FormulaSheetReference::Sheet,
        ),
    }
}

fn resolve_name_reference(
    name: &ParsedNameReference,
    environment: &impl FormulaEnvironment,
) -> FormulaNameReference {
    match name {
        ParsedNameReference::Contextual(name) => FormulaNameReference::Contextual(name.clone()),
        ParsedNameReference::WorkbookQualified(name) => {
            environment.resolve_workbook_name(name).map_or_else(
                || FormulaNameReference::Unresolved {
                    scope: FormulaNameScope::Workbook,
                    name: name.clone(),
                },
                FormulaNameReference::Explicit,
            )
        }
        ParsedNameReference::WorksheetQualified { sheet, name } => {
            resolve_worksheet_name_reference(sheet, name, environment)
        }
    }
}

fn resolve_worksheet_name_reference(
    sheet: &FormulaLookupName,
    name: &FormulaLookupName,
    environment: &impl FormulaEnvironment,
) -> FormulaNameReference {
    let Some(sheet_id) = environment.resolve_sheet(sheet) else {
        return FormulaNameReference::Unresolved {
            scope: FormulaNameScope::Worksheet(FormulaSheetReference::Broken),
            name: name.clone(),
        };
    };
    environment
        .resolve_worksheet_name(sheet_id, name)
        .map_or_else(
            || FormulaNameReference::Unresolved {
                scope: FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(sheet_id)),
                name: name.clone(),
            },
            FormulaNameReference::Explicit,
        )
}
