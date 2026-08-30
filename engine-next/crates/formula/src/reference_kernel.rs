//! Rebuild-time resolution and evaluation for the active reference kernel.

use msheet_next_semantics::{
    CellAddress, CellCoordinate, DefinedNameId, ScalarValue, SheetId, SpreadsheetError,
};

use crate::evaluation::{evaluate_binary, evaluate_unary};
use crate::function::evaluate_scalar_function;
use crate::{
    AxisReference, Formula, FormulaArgument, FormulaCellReference, FormulaFunctionId,
    FormulaLookupName, FormulaNameReference, FormulaNameScope, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, FormulaSheetReference,
};

/// Concrete result of resolving one direct cell-reference occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ResolvedCellTarget {
    /// Exact cell in the candidate workbook.
    Cell(CellAddress),
    /// Missing sheet or out-of-domain relative coordinate.
    Invalid,
    /// Missing explicit definition or unresolved contextual lookup.
    MissingName,
}

/// Candidate result of resolving one retained defined-name identity or lookup.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaDefinedNameTarget {
    /// Current direct-cell target.
    Cell(CellAddress),
    /// Once-valid target permanently invalidated by structural deletion.
    DeletedCell,
}

/// Rebuild-local resolved occurrence targets for one formula cell.
#[derive(Clone, Debug)]
pub struct ResolvedCellReferences {
    targets: Vec<(FormulaNodeId, ResolvedCellTarget)>,
}

impl ResolvedCellReferences {
    /// Returns the target of one stored reference occurrence.
    #[must_use]
    pub fn target(&self, node_id: FormulaNodeId) -> Option<ResolvedCellTarget> {
        self.targets
            .binary_search_by_key(&node_id, |target| target.0)
            .ok()
            .and_then(|index| self.targets.get(index))
            .map(|target| target.1)
    }

    /// Iterates exact resolved cell dependencies in occurrence order.
    pub fn resolved_cells(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.targets.iter().filter_map(|target| match target.1 {
            ResolvedCellTarget::Cell(address) => Some(address),
            ResolvedCellTarget::Invalid | ResolvedCellTarget::MissingName => None,
        })
    }
}

/// Candidate lookup boundary for rebuild-time reference resolution.
pub trait ReferenceKernelEnvironment {
    /// Returns whether a stable sheet identity belongs to the candidate.
    fn contains_sheet(&self, sheet_id: SheetId) -> bool;

    /// Returns the target of one exact retained definition identity.
    fn resolve_explicit_name(&self, name_id: DefinedNameId) -> Option<FormulaDefinedNameTarget>;

    /// Resolves a placement-contextual worksheet-first, then workbook lookup.
    fn resolve_contextual_name(
        &self,
        sheet_id: SheetId,
        name: &FormulaLookupName,
    ) -> Option<FormulaDefinedNameTarget>;
}

/// Resolves stored references from their containing cell address.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceKernelFormulaResolver;

impl ReferenceKernelFormulaResolver {
    /// Resolves direct cell and defined-name occurrences against a candidate.
    #[must_use]
    pub fn resolve(
        formula: &Formula,
        address: CellAddress,
        environment: &impl ReferenceKernelEnvironment,
    ) -> ResolvedCellReferences {
        let mut targets = Vec::new();
        resolve_node(formula.root(), address, environment, &mut targets);
        targets.sort_by_key(|target| target.0);
        ResolvedCellReferences { targets }
    }
}

/// Evaluates the active formula subset using rebuild-local resolved references.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceKernelFormulaEvaluator;

impl ReferenceKernelFormulaEvaluator {
    /// Evaluates registered scalar functions with occurrence-keyed random values.
    #[must_use]
    pub fn evaluate(
        formula: &Formula,
        references: &ResolvedCellReferences,
        mut read_cell: impl FnMut(CellAddress) -> Option<ScalarValue>,
        mut random_value: impl FnMut(FormulaNodeId) -> Option<ScalarValue>,
    ) -> ScalarValue {
        evaluate_node(
            formula.root(),
            references,
            &mut read_cell,
            &mut random_value,
        )
    }
}

fn resolve_node(
    node: &FormulaNode<FormulaReference>,
    address: CellAddress,
    environment: &impl ReferenceKernelEnvironment,
    targets: &mut Vec<(FormulaNodeId, ResolvedCellTarget)>,
) {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => {}
        FormulaNodeKind::Unary { operand, .. } => {
            resolve_node(operand, address, environment, targets);
        }
        FormulaNodeKind::Binary { left, right, .. } => {
            resolve_node(left, address, environment, targets);
            resolve_node(right, address, environment, targets);
        }
        FormulaNodeKind::Function { arguments, .. } => {
            for argument in arguments {
                if let FormulaArgument::Expression(expression) = argument {
                    resolve_node(expression, address, environment, targets);
                }
            }
        }
        FormulaNodeKind::Reference(FormulaReference::Cell(reference)) => {
            targets.push((
                node.id(),
                resolve_cell(reference, address, &mut |sheet_id| {
                    environment.contains_sheet(sheet_id)
                }),
            ));
        }
        FormulaNodeKind::Reference(
            FormulaReference::InvalidCell | FormulaReference::DeletedCell,
        ) => {
            targets.push((node.id(), ResolvedCellTarget::Invalid));
        }
        FormulaNodeKind::Reference(FormulaReference::Name(reference)) => {
            targets.push((node.id(), resolve_name(reference, address, environment)));
        }
    }
}

fn resolve_name(
    reference: &FormulaNameReference,
    address: CellAddress,
    environment: &impl ReferenceKernelEnvironment,
) -> ResolvedCellTarget {
    let target = match reference {
        FormulaNameReference::Contextual(name) => {
            environment.resolve_contextual_name(address.sheet_id(), name)
        }
        FormulaNameReference::Explicit(name_id) => environment.resolve_explicit_name(*name_id),
        FormulaNameReference::Unresolved { scope, .. } => {
            return match scope {
                FormulaNameScope::Workbook => ResolvedCellTarget::MissingName,
                FormulaNameScope::Worksheet(FormulaSheetReference::Broken) => {
                    ResolvedCellTarget::Invalid
                }
                FormulaNameScope::Worksheet(FormulaSheetReference::Current) => {
                    unresolved_worksheet_name(address.sheet_id(), environment)
                }
                FormulaNameScope::Worksheet(FormulaSheetReference::Sheet(sheet_id)) => {
                    unresolved_worksheet_name(*sheet_id, environment)
                }
            };
        }
    };
    match target {
        None => ResolvedCellTarget::MissingName,
        Some(FormulaDefinedNameTarget::DeletedCell) => ResolvedCellTarget::Invalid,
        Some(FormulaDefinedNameTarget::Cell(target)) => {
            if environment.contains_sheet(target.sheet_id()) {
                ResolvedCellTarget::Cell(target)
            } else {
                ResolvedCellTarget::Invalid
            }
        }
    }
}

fn unresolved_worksheet_name(
    sheet_id: SheetId,
    environment: &impl ReferenceKernelEnvironment,
) -> ResolvedCellTarget {
    if environment.contains_sheet(sheet_id) {
        ResolvedCellTarget::MissingName
    } else {
        ResolvedCellTarget::Invalid
    }
}

fn resolve_cell(
    reference: &FormulaCellReference,
    address: CellAddress,
    contains_sheet: &mut impl FnMut(SheetId) -> bool,
) -> ResolvedCellTarget {
    let Some(coordinate) =
        resolve_coordinate(address.coordinate(), reference.row(), reference.column())
    else {
        return ResolvedCellTarget::Invalid;
    };
    let sheet_id = match reference.sheet() {
        FormulaSheetReference::Current => Some(address.sheet_id()),
        FormulaSheetReference::Sheet(sheet_id) => contains_sheet(*sheet_id).then_some(*sheet_id),
        FormulaSheetReference::Broken => None,
    };
    sheet_id.map_or(ResolvedCellTarget::Invalid, |sheet_id| {
        ResolvedCellTarget::Cell(CellAddress::new(sheet_id, coordinate))
    })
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

fn evaluate_node(
    node: &FormulaNode<FormulaReference>,
    references: &ResolvedCellReferences,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
    random_value: &mut impl FnMut(FormulaNodeId) -> Option<ScalarValue>,
) -> ScalarValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => value.clone(),
        FormulaNodeKind::Unary { operator, operand } => evaluate_unary(
            *operator,
            &evaluate_node(operand, references, read_cell, random_value),
        ),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => evaluate_binary(
            *operator,
            &evaluate_node(left, references, read_cell, random_value),
            &evaluate_node(right, references, read_cell, random_value),
        ),
        FormulaNodeKind::Reference(_) => evaluate_reference(node.id(), references, read_cell),
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } if function_id.token() == FormulaFunctionId::RAND.token() && arguments.is_empty() => {
            match random_value(node.id()) {
                Some(value) => value,
                None => ScalarValue::Error(SpreadsheetError::Calculation),
            }
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            let evaluated = arguments
                .iter()
                .map(|argument| match argument {
                    FormulaArgument::Omitted => ScalarValue::Error(SpreadsheetError::Calculation),
                    FormulaArgument::Expression(expression) => {
                        evaluate_node(expression, references, read_cell, random_value)
                    }
                })
                .collect::<Vec<_>>();
            evaluate_scalar_function(*function_id, &evaluated)
        }
    }
}

fn evaluate_reference(
    node_id: FormulaNodeId,
    references: &ResolvedCellReferences,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
) -> ScalarValue {
    match references.target(node_id) {
        Some(ResolvedCellTarget::Cell(address)) => {
            read_cell(address).unwrap_or(ScalarValue::Error(SpreadsheetError::Reference))
        }
        Some(ResolvedCellTarget::Invalid) => ScalarValue::Error(SpreadsheetError::Reference),
        Some(ResolvedCellTarget::MissingName) => ScalarValue::Error(SpreadsheetError::Name),
        None => ScalarValue::Error(SpreadsheetError::Calculation),
    }
}
