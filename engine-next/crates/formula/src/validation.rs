//! Validation and normalization of direct canonical formula input.

use crate::{
    BindingEnvironment, CanonicalCellReference, CanonicalFormula, CanonicalNameReference,
    CanonicalNameScope, CanonicalReference, CanonicalSheetReference, CanonicalValidationError,
    FormulaBinder, FormulaFunctionId, FormulaLookupName, FormulaNodeId,
};
use msheet_next_semantics::CellAddress;

impl FormulaBinder {
    /// Validates and normalizes direct canonical input for one cell address.
    ///
    /// Resolvable unresolved descriptors become stable explicit targets; truly
    /// missing targets remain durable lookup descriptors for calculation rebuilds.
    ///
    /// # Errors
    ///
    /// Returns [`CanonicalValidationError`] for a contract mismatch, foreign
    /// identity or formula address, or unknown function.
    pub fn validate_canonical(
        formula: &CanonicalFormula,
        address: CellAddress,
        environment: &impl BindingEnvironment,
    ) -> Result<CanonicalFormula, CanonicalValidationError> {
        validate_context(formula, address, environment)?;
        formula.try_map_targets(
            &mut |node_id, reference| rebind_reference(node_id, reference, environment),
            &mut |node_id, function_id| validate_function(node_id, function_id, environment),
        )
    }
}

fn validate_context(
    formula: &CanonicalFormula,
    address: CellAddress,
    environment: &impl BindingEnvironment,
) -> Result<(), CanonicalValidationError> {
    if formula.semantic_contract() != environment.semantic_contract() {
        return Err(CanonicalValidationError::SemanticContractMismatch {
            formula: formula.semantic_contract(),
            workbook: environment.semantic_contract(),
        });
    }
    if !environment.contains_sheet(address.sheet_id()) {
        return Err(CanonicalValidationError::UnknownFormulaSheet(
            address.sheet_id(),
        ));
    }
    Ok(())
}

fn validate_function(
    node_id: FormulaNodeId,
    function_id: FormulaFunctionId,
    environment: &impl BindingEnvironment,
) -> Result<(), CanonicalValidationError> {
    if environment.contains_function(function_id) {
        Ok(())
    } else {
        Err(CanonicalValidationError::UnknownFunction {
            node: node_id,
            function_id,
        })
    }
}

fn rebind_reference(
    node_id: FormulaNodeId,
    reference: &CanonicalReference,
    environment: &impl BindingEnvironment,
) -> Result<CanonicalReference, CanonicalValidationError> {
    match reference {
        CanonicalReference::Cell(cell) => {
            Ok(CanonicalReference::Cell(CanonicalCellReference::new(
                rebind_sheet(node_id, cell.sheet(), environment)?,
                cell.row(),
                cell.column(),
            )))
        }
        CanonicalReference::Name(name) => Ok(CanonicalReference::Name(rebind_name(
            node_id,
            name,
            environment,
        )?)),
    }
}

fn rebind_sheet(
    node_id: FormulaNodeId,
    sheet: &CanonicalSheetReference,
    environment: &impl BindingEnvironment,
) -> Result<CanonicalSheetReference, CanonicalValidationError> {
    match sheet {
        CanonicalSheetReference::Current => Ok(CanonicalSheetReference::Current),
        CanonicalSheetReference::Explicit(sheet_id) => {
            if environment.contains_sheet(*sheet_id) {
                Ok(CanonicalSheetReference::Explicit(*sheet_id))
            } else {
                Err(CanonicalValidationError::UnknownSheet {
                    node: node_id,
                    sheet_id: *sheet_id,
                })
            }
        }
        CanonicalSheetReference::Unresolved(name) => {
            Ok(environment.resolve_sheet(name).map_or_else(
                || CanonicalSheetReference::Unresolved(name.clone()),
                CanonicalSheetReference::Explicit,
            ))
        }
    }
}

fn rebind_name(
    node_id: FormulaNodeId,
    reference: &CanonicalNameReference,
    environment: &impl BindingEnvironment,
) -> Result<CanonicalNameReference, CanonicalValidationError> {
    match reference {
        CanonicalNameReference::Contextual(name) => {
            Ok(CanonicalNameReference::Contextual(name.clone()))
        }
        CanonicalNameReference::Explicit(name_id) => {
            if environment.contains_defined_name(*name_id) {
                Ok(CanonicalNameReference::Explicit(*name_id))
            } else {
                Err(CanonicalValidationError::UnknownDefinedName {
                    node: node_id,
                    name_id: *name_id,
                })
            }
        }
        CanonicalNameReference::Unresolved { scope, name } => {
            rebind_unresolved_name(node_id, scope, name, environment)
        }
    }
}

fn rebind_unresolved_name(
    node_id: FormulaNodeId,
    scope: &CanonicalNameScope,
    name: &FormulaLookupName,
    environment: &impl BindingEnvironment,
) -> Result<CanonicalNameReference, CanonicalValidationError> {
    match scope {
        CanonicalNameScope::Workbook => Ok(environment.resolve_workbook_name(name).map_or_else(
            || CanonicalNameReference::Unresolved {
                scope: CanonicalNameScope::Workbook,
                name: name.clone(),
            },
            CanonicalNameReference::Explicit,
        )),
        CanonicalNameScope::Worksheet(sheet) => {
            let rebound_sheet = rebind_sheet(node_id, sheet, environment)?;
            let CanonicalSheetReference::Explicit(sheet_id) = rebound_sheet else {
                return Ok(CanonicalNameReference::Unresolved {
                    scope: CanonicalNameScope::Worksheet(rebound_sheet),
                    name: name.clone(),
                });
            };
            Ok(environment
                .resolve_worksheet_name(sheet_id, name)
                .map_or_else(
                    || CanonicalNameReference::Unresolved {
                        scope: CanonicalNameScope::Worksheet(CanonicalSheetReference::Explicit(
                            sheet_id,
                        )),
                        name: name.clone(),
                    },
                    CanonicalNameReference::Explicit,
                ))
        }
    }
}
