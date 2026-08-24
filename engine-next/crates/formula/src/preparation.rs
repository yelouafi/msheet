//! Derivation of placement-specific bindings from canonical formula meaning.

use std::sync::Arc;

use msheet_next_semantics::{CellAddress, CellCoordinate, DefinedNameId, SheetId};

use crate::{
    AxisReference, CanonicalCellReference, CanonicalFormula, CanonicalNameReference,
    CanonicalNameScope, CanonicalReference, CanonicalSheetReference, FormulaArgument,
    FormulaDependency, FormulaFunctionId, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaPlacement, FormulaPreparationError, PreparationEnvironment,
    PreparedBinding, PreparedCellTarget, PreparedFormula, PreparedNameTarget,
    PreparedReferenceTarget,
};

/// Stateless service that derives a prepared binding overlay.
#[derive(Clone, Copy, Debug, Default)]
pub struct FormulaPreparer;

impl FormulaPreparer {
    /// Prepares one shared canonical AST for an exact version and placement.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaPreparationError`] for a semantic-contract mismatch,
    /// foreign placement or stable target, or unknown function identity.
    pub fn prepare(
        canonical: Arc<CanonicalFormula>,
        placement: FormulaPlacement,
        environment: &impl PreparationEnvironment,
    ) -> Result<PreparedFormula, FormulaPreparationError> {
        validate_context(&canonical, placement, environment)?;
        let mut output = PreparationOutput::default();
        PreparationSession {
            placement,
            environment,
            output: &mut output,
        }
        .prepare_node(canonical.root())?;
        output.bindings.sort_by_key(PreparedBinding::node_id);
        output.dependencies.sort_unstable();
        output.dependencies.dedup();
        Ok(PreparedFormula::new(
            canonical,
            environment.read_identity(),
            placement,
            output.bindings,
            output.dependencies,
        ))
    }
}

#[derive(Default)]
struct PreparationOutput {
    bindings: Vec<PreparedBinding>,
    dependencies: Vec<FormulaDependency>,
}

enum PreparedSheet {
    Resolved(SheetId),
    Unresolved(msheet_next_semantics::UnresolvedSheetSymbolId),
}

struct PreparationSession<'environment, 'output, Environment> {
    placement: FormulaPlacement,
    environment: &'environment Environment,
    output: &'output mut PreparationOutput,
}

impl<Environment: PreparationEnvironment> PreparationSession<'_, '_, Environment> {
    fn prepare_node(
        &mut self,
        node: &FormulaNode<CanonicalReference>,
    ) -> Result<(), FormulaPreparationError> {
        match node.kind() {
            FormulaNodeKind::Scalar(_) => Ok(()),
            FormulaNodeKind::Unary { operand, .. } => self.prepare_node(operand),
            FormulaNodeKind::Binary { left, right, .. } => {
                self.prepare_node(left)?;
                self.prepare_node(right)
            }
            FormulaNodeKind::Function {
                function_id,
                arguments,
            } => {
                self.validate_function(node.id(), *function_id)?;
                self.prepare_arguments(arguments)
            }
            FormulaNodeKind::Reference(reference) => {
                let target = self.prepare_reference(node.id(), reference)?;
                self.output
                    .bindings
                    .push(PreparedBinding::new(node.id(), target));
                Ok(())
            }
        }
    }

    fn prepare_arguments(
        &mut self,
        arguments: &[FormulaArgument<CanonicalReference>],
    ) -> Result<(), FormulaPreparationError> {
        for argument in arguments {
            if let FormulaArgument::Expression(expression) = argument {
                self.prepare_node(expression)?;
            }
        }
        Ok(())
    }

    fn validate_function(
        &self,
        node_id: FormulaNodeId,
        function_id: FormulaFunctionId,
    ) -> Result<(), FormulaPreparationError> {
        if self.environment.contains_function(function_id) {
            Ok(())
        } else {
            Err(FormulaPreparationError::UnknownFunction {
                node: node_id,
                function_id,
            })
        }
    }

    fn prepare_reference(
        &mut self,
        node_id: FormulaNodeId,
        reference: &CanonicalReference,
    ) -> Result<PreparedReferenceTarget, FormulaPreparationError> {
        match reference {
            CanonicalReference::Cell(cell) => self
                .prepare_cell(node_id, cell)
                .map(PreparedReferenceTarget::Cell),
            CanonicalReference::Name(name) => self
                .prepare_name(node_id, name)
                .map(PreparedReferenceTarget::Name),
        }
    }

    fn prepare_cell(
        &mut self,
        node_id: FormulaNodeId,
        cell: &CanonicalCellReference,
    ) -> Result<PreparedCellTarget, FormulaPreparationError> {
        let prepared_sheet = self.prepare_sheet(node_id, cell.sheet())?;
        let Some(coordinate) =
            resolve_coordinate(self.placement.coordinate(), cell.row(), cell.column())
        else {
            return Ok(PreparedCellTarget::InvalidReference);
        };
        match prepared_sheet {
            PreparedSheet::Resolved(sheet_id) => {
                let address = CellAddress::new(sheet_id, coordinate);
                self.output
                    .dependencies
                    .push(FormulaDependency::Cell(address));
                Ok(PreparedCellTarget::Resolved(address))
            }
            PreparedSheet::Unresolved(symbol_id) => {
                self.output
                    .dependencies
                    .push(FormulaDependency::UnresolvedSheet(symbol_id));
                Ok(PreparedCellTarget::UnresolvedSheet {
                    symbol_id,
                    coordinate,
                })
            }
        }
    }

    fn prepare_sheet(
        &self,
        node_id: FormulaNodeId,
        sheet: &CanonicalSheetReference,
    ) -> Result<PreparedSheet, FormulaPreparationError> {
        match sheet {
            CanonicalSheetReference::Current => {
                Ok(PreparedSheet::Resolved(self.placement.sheet_id()))
            }
            CanonicalSheetReference::Explicit(sheet_id) => {
                if self.environment.contains_sheet(*sheet_id) {
                    Ok(PreparedSheet::Resolved(*sheet_id))
                } else {
                    Err(FormulaPreparationError::UnknownSheet {
                        node: node_id,
                        sheet_id: *sheet_id,
                    })
                }
            }
            CanonicalSheetReference::Unresolved(name) => {
                Ok(self.environment.resolve_sheet(name).map_or_else(
                    || {
                        PreparedSheet::Unresolved(self.environment.unresolved_sheet_symbol(
                            node_id,
                            self.placement,
                            name,
                        ))
                    },
                    PreparedSheet::Resolved,
                ))
            }
        }
    }

    fn prepare_name(
        &mut self,
        node_id: FormulaNodeId,
        name: &CanonicalNameReference,
    ) -> Result<PreparedNameTarget, FormulaPreparationError> {
        match name {
            CanonicalNameReference::Contextual(name) => {
                let resolved = self
                    .environment
                    .resolve_worksheet_name(self.placement.sheet_id(), name)
                    .or_else(|| self.environment.resolve_workbook_name(name));
                Ok(self.prepare_name_result(node_id, name, resolved))
            }
            CanonicalNameReference::Explicit(name_id) => {
                self.prepare_explicit_name(node_id, *name_id)
            }
            CanonicalNameReference::Unresolved { scope, name } => {
                self.prepare_unresolved_name(node_id, scope, name)
            }
        }
    }

    fn prepare_explicit_name(
        &mut self,
        node_id: FormulaNodeId,
        name_id: DefinedNameId,
    ) -> Result<PreparedNameTarget, FormulaPreparationError> {
        if !self.environment.contains_defined_name(name_id) {
            return Err(FormulaPreparationError::UnknownDefinedName {
                node: node_id,
                name_id,
            });
        }
        self.output
            .dependencies
            .push(FormulaDependency::DefinedName(name_id));
        Ok(PreparedNameTarget::Resolved(name_id))
    }

    fn prepare_unresolved_name(
        &mut self,
        node_id: FormulaNodeId,
        scope: &CanonicalNameScope,
        name: &FormulaLookupName,
    ) -> Result<PreparedNameTarget, FormulaPreparationError> {
        let resolved = match scope {
            CanonicalNameScope::Workbook => self.environment.resolve_workbook_name(name),
            CanonicalNameScope::Worksheet(sheet) => match self.prepare_sheet(node_id, sheet)? {
                PreparedSheet::Resolved(sheet_id) => {
                    self.environment.resolve_worksheet_name(sheet_id, name)
                }
                PreparedSheet::Unresolved(symbol_id) => {
                    self.output
                        .dependencies
                        .push(FormulaDependency::UnresolvedSheet(symbol_id));
                    None
                }
            },
        };
        Ok(self.prepare_name_result(node_id, name, resolved))
    }

    fn prepare_name_result(
        &mut self,
        node_id: FormulaNodeId,
        name: &FormulaLookupName,
        resolved: Option<DefinedNameId>,
    ) -> PreparedNameTarget {
        if let Some(name_id) = resolved {
            self.output
                .dependencies
                .push(FormulaDependency::DefinedName(name_id));
            PreparedNameTarget::Resolved(name_id)
        } else {
            let symbol_id = self
                .environment
                .unresolved_name_symbol(node_id, self.placement, name);
            self.output
                .dependencies
                .push(FormulaDependency::UnresolvedName(symbol_id));
            PreparedNameTarget::Unresolved(symbol_id)
        }
    }
}

fn validate_context(
    canonical: &CanonicalFormula,
    placement: FormulaPlacement,
    environment: &impl PreparationEnvironment,
) -> Result<(), FormulaPreparationError> {
    if canonical.semantic_contract() != environment.semantic_contract() {
        return Err(FormulaPreparationError::SemanticContractMismatch {
            formula: canonical.semantic_contract(),
            workbook: environment.semantic_contract(),
        });
    }
    if !environment.contains_sheet(placement.sheet_id()) {
        return Err(FormulaPreparationError::UnknownPlacementSheet(
            placement.sheet_id(),
        ));
    }
    Ok(())
}

fn resolve_coordinate(
    anchor: CellCoordinate,
    row: AxisReference,
    column: AxisReference,
) -> Option<CellCoordinate> {
    Some(CellCoordinate::new(
        resolve_axis(anchor.row(), row)?,
        resolve_axis(anchor.column(), column)?,
    ))
}

fn resolve_axis(anchor: u32, reference: AxisReference) -> Option<u32> {
    match reference {
        AxisReference::Absolute(index) => Some(index),
        AxisReference::Relative(offset) => {
            u32::try_from(i64::from(anchor) + i64::from(offset)).ok()
        }
    }
}
