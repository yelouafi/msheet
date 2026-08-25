//! Validation, reference resolution, and evaluation for direct-cell formulas.

use std::fmt;

use msheet_next_semantics::{CellAddress, CellCoordinate, ScalarValue, SpreadsheetError};

use crate::evaluation::{evaluate_binary, evaluate_unary, is_basic_arithmetic};
use crate::{
    AxisReference, BindingEnvironment, CanonicalCellReference, CanonicalFormula,
    CanonicalReference, CanonicalSheetReference, FormulaAst, FormulaNode, FormulaNodeId,
    FormulaNodeKind, UnboundReference,
};

/// Formula shape excluded from direct-cell-reference calculation.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum DirectCellFormulaError {
    /// Defined names are outside this vertical.
    NameReference {
        /// Occurrence containing the name.
        node: FormulaNodeId,
    },
    /// Functions are outside this vertical.
    Function {
        /// Occurrence containing the invocation.
        node: FormulaNodeId,
    },
    /// The binary operator is outside the arithmetic subset.
    UnsupportedBinaryOperator {
        /// Occurrence containing the operator.
        node: FormulaNodeId,
        /// Unsupported canonical operator.
        operator: crate::BinaryOperator,
    },
}

impl fmt::Display for DirectCellFormulaError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "unsupported direct-cell formula: {self:?}")
    }
}

impl std::error::Error for DirectCellFormulaError {}

/// Stateless validator for the direct-cell-reference formula subset.
#[derive(Clone, Copy, Debug, Default)]
pub struct DirectCellFormulaValidator;

impl DirectCellFormulaValidator {
    /// Validates locale-neutral input before workbook binding.
    ///
    /// # Errors
    ///
    /// Returns [`DirectCellFormulaError`] for names, functions, or unsupported
    /// operators.
    pub fn validate_unbound(
        formula: &FormulaAst<UnboundReference>,
    ) -> Result<(), DirectCellFormulaError> {
        validate_node(formula.root(), &is_unbound_cell)
    }

    /// Validates durable canonical input.
    ///
    /// # Errors
    ///
    /// Returns [`DirectCellFormulaError`] for names, functions, or unsupported
    /// operators.
    pub fn validate_canonical(formula: &CanonicalFormula) -> Result<(), DirectCellFormulaError> {
        validate_node(formula.root(), &is_canonical_cell)
    }
}

/// Concrete result of resolving one direct cell-reference occurrence.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ResolvedCellTarget {
    /// Exact cell in the candidate workbook.
    Cell(CellAddress),
    /// Missing sheet or out-of-domain relative coordinate.
    Invalid,
}

/// Rebuild-local occurrence bindings for one formula cell.
#[derive(Clone, Debug)]
pub struct ResolvedCellReferences {
    bindings: Vec<(FormulaNodeId, ResolvedCellTarget)>,
}

impl ResolvedCellReferences {
    /// Returns the target of one canonical reference occurrence.
    #[must_use]
    pub fn target(&self, node_id: FormulaNodeId) -> Option<ResolvedCellTarget> {
        self.bindings
            .binary_search_by_key(&node_id, |binding| binding.0)
            .ok()
            .and_then(|index| self.bindings.get(index))
            .map(|binding| binding.1)
    }

    /// Iterates exact resolved cell dependencies in occurrence order.
    pub fn resolved_cells(&self) -> impl Iterator<Item = CellAddress> + '_ {
        self.bindings.iter().filter_map(|binding| match binding.1 {
            ResolvedCellTarget::Cell(address) => Some(address),
            ResolvedCellTarget::Invalid => None,
        })
    }
}

/// Resolves canonical direct references from their containing cell address.
#[derive(Clone, Copy, Debug, Default)]
pub struct DirectCellFormulaResolver;

impl DirectCellFormulaResolver {
    /// Resolves every reference occurrence against the candidate workbook.
    #[must_use]
    pub fn resolve(
        formula: &CanonicalFormula,
        address: CellAddress,
        environment: &impl BindingEnvironment,
    ) -> ResolvedCellReferences {
        let mut bindings = Vec::new();
        resolve_node(formula.root(), address, environment, &mut bindings);
        bindings.sort_by_key(|binding| binding.0);
        ResolvedCellReferences { bindings }
    }
}

/// Evaluates a canonical formula using its rebuild-local resolved references.
#[derive(Clone, Copy, Debug, Default)]
pub struct DirectCellFormulaEvaluator;

impl DirectCellFormulaEvaluator {
    /// Evaluates a formula whose formula precedents have already calculated.
    #[must_use]
    pub fn evaluate(
        formula: &CanonicalFormula,
        references: &ResolvedCellReferences,
        mut read_cell: impl FnMut(CellAddress) -> Option<ScalarValue>,
    ) -> ScalarValue {
        evaluate_node(formula.root(), references, &mut read_cell)
    }
}

fn validate_node<Target>(
    node: &FormulaNode<Target>,
    is_cell: &impl Fn(&Target) -> bool,
) -> Result<(), DirectCellFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => Ok(()),
        FormulaNodeKind::Unary { operand, .. } => validate_node(operand, is_cell),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            if !is_basic_arithmetic(*operator) {
                return Err(DirectCellFormulaError::UnsupportedBinaryOperator {
                    node: node.id(),
                    operator: *operator,
                });
            }
            validate_node(left, is_cell)?;
            validate_node(right, is_cell)
        }
        FormulaNodeKind::Function { .. } => {
            Err(DirectCellFormulaError::Function { node: node.id() })
        }
        FormulaNodeKind::Reference(target) if is_cell(target) => Ok(()),
        FormulaNodeKind::Reference(_) => {
            Err(DirectCellFormulaError::NameReference { node: node.id() })
        }
    }
}

const fn is_unbound_cell(reference: &UnboundReference) -> bool {
    matches!(reference, UnboundReference::Cell(_))
}

const fn is_canonical_cell(reference: &CanonicalReference) -> bool {
    matches!(reference, CanonicalReference::Cell(_))
}

fn resolve_node(
    node: &FormulaNode<CanonicalReference>,
    address: CellAddress,
    environment: &impl BindingEnvironment,
    bindings: &mut Vec<(FormulaNodeId, ResolvedCellTarget)>,
) {
    match node.kind() {
        FormulaNodeKind::Scalar(_) | FormulaNodeKind::Function { .. } => {}
        FormulaNodeKind::Unary { operand, .. } => {
            resolve_node(operand, address, environment, bindings);
        }
        FormulaNodeKind::Binary { left, right, .. } => {
            resolve_node(left, address, environment, bindings);
            resolve_node(right, address, environment, bindings);
        }
        FormulaNodeKind::Reference(CanonicalReference::Cell(reference)) => {
            bindings.push((node.id(), resolve_cell(reference, address, environment)));
        }
        FormulaNodeKind::Reference(CanonicalReference::Name(_)) => {
            bindings.push((node.id(), ResolvedCellTarget::Invalid));
        }
    }
}

fn resolve_cell(
    reference: &CanonicalCellReference,
    address: CellAddress,
    environment: &impl BindingEnvironment,
) -> ResolvedCellTarget {
    let Some(coordinate) =
        resolve_coordinate(address.coordinate(), reference.row(), reference.column())
    else {
        return ResolvedCellTarget::Invalid;
    };
    let sheet_id = match reference.sheet() {
        CanonicalSheetReference::Current => Some(address.sheet_id()),
        CanonicalSheetReference::Explicit(sheet_id) => {
            environment.contains_sheet(*sheet_id).then_some(*sheet_id)
        }
        CanonicalSheetReference::Unresolved(name) => environment.resolve_sheet(name),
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
    node: &FormulaNode<CanonicalReference>,
    references: &ResolvedCellReferences,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
) -> ScalarValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => value.clone(),
        FormulaNodeKind::Unary { operator, operand } => {
            evaluate_unary(*operator, &evaluate_node(operand, references, read_cell))
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => evaluate_binary(
            *operator,
            &evaluate_node(left, references, read_cell),
            &evaluate_node(right, references, read_cell),
        ),
        FormulaNodeKind::Reference(_) => evaluate_reference(node.id(), references, read_cell),
        FormulaNodeKind::Function { .. } => ScalarValue::Error(SpreadsheetError::Calculation),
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
        None => ScalarValue::Error(SpreadsheetError::Calculation),
    }
}
