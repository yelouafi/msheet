//! Validation and evaluation for the direct-cell-reference formula vertical.

use std::fmt;

use msheet_next_semantics::{CellAddress, ScalarValue, SpreadsheetError};

use crate::evaluation::{evaluate_binary, evaluate_unary, is_basic_arithmetic};
use crate::{
    CanonicalReference, FormulaAst, FormulaNode, FormulaNodeId, FormulaNodeKind,
    PreparedCellTarget, PreparedFormula, PreparedReferenceTarget, UnboundReference,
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

    /// Validates durable canonical input before placement preparation.
    ///
    /// # Errors
    ///
    /// Returns [`DirectCellFormulaError`] for names, functions, or unsupported
    /// operators.
    pub fn validate_canonical(
        formula: &FormulaAst<CanonicalReference>,
    ) -> Result<(), DirectCellFormulaError> {
        validate_node(formula.root(), &is_canonical_cell)
    }
}

/// Evaluates one prepared direct-cell formula through a candidate-bound reader.
#[derive(Clone, Copy, Debug, Default)]
pub struct PreparedFormulaEvaluator;

impl PreparedFormulaEvaluator {
    /// Evaluates a formula whose precedents have already been calculated.
    #[must_use]
    pub fn evaluate(
        formula: &PreparedFormula,
        mut read_cell: impl FnMut(CellAddress) -> Option<ScalarValue>,
    ) -> ScalarValue {
        evaluate_node(formula.canonical().root(), formula, &mut read_cell)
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

fn evaluate_node(
    node: &FormulaNode<CanonicalReference>,
    formula: &PreparedFormula,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
) -> ScalarValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => value.clone(),
        FormulaNodeKind::Unary { operator, operand } => {
            evaluate_unary(*operator, &evaluate_node(operand, formula, read_cell))
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => evaluate_binary(
            *operator,
            &evaluate_node(left, formula, read_cell),
            &evaluate_node(right, formula, read_cell),
        ),
        FormulaNodeKind::Reference(_) => evaluate_reference(node.id(), formula, read_cell),
        FormulaNodeKind::Function { .. } => ScalarValue::Error(SpreadsheetError::Calculation),
    }
}

fn evaluate_reference(
    node_id: FormulaNodeId,
    formula: &PreparedFormula,
    read_cell: &mut impl FnMut(CellAddress) -> Option<ScalarValue>,
) -> ScalarValue {
    let Some(binding) = formula.binding(node_id) else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    match binding.target() {
        PreparedReferenceTarget::Cell(PreparedCellTarget::Resolved(address)) => {
            read_cell(*address).unwrap_or(ScalarValue::Error(SpreadsheetError::Reference))
        }
        PreparedReferenceTarget::Cell(
            PreparedCellTarget::MissingSheet { .. }
            | PreparedCellTarget::UnresolvedSheet { .. }
            | PreparedCellTarget::InvalidReference,
        ) => ScalarValue::Error(SpreadsheetError::Reference),
        PreparedReferenceTarget::Name(_) => ScalarValue::Error(SpreadsheetError::Name),
    }
}
