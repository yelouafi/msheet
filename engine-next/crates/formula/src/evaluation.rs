//! Validation and direct evaluation of the initial reference-free subset.

use std::fmt;

use msheet_next_semantics::{ScalarValue, SpreadsheetError, SpreadsheetNumber};

use crate::{
    BinaryOperator, FormulaAst, FormulaNode, FormulaNodeId, FormulaNodeKind, UnaryOperator,
};

/// Formula shape excluded from the initial reference-free calculation vertical.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ReferenceFreeFormulaError {
    /// Cell, range, or name references require the later dependency vertical.
    Reference {
        /// Occurrence containing the reference.
        node: FormulaNodeId,
    },
    /// Functions require the later function-registry vertical.
    Function {
        /// Occurrence containing the function invocation.
        node: FormulaNodeId,
    },
    /// The binary operator is outside the initial arithmetic subset.
    UnsupportedBinaryOperator {
        /// Occurrence containing the operator.
        node: FormulaNodeId,
        /// Canonical operator that is not yet supported.
        operator: BinaryOperator,
    },
}

impl fmt::Display for ReferenceFreeFormulaError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "unsupported reference-free formula: {self:?}")
    }
}

impl std::error::Error for ReferenceFreeFormulaError {}

/// Direct validator and eager evaluator for scalar, reference-free formulas.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceFreeFormulaEvaluator;

impl ReferenceFreeFormulaEvaluator {
    /// Validates that a formula uses only scalars, unary operators, and basic arithmetic.
    ///
    /// # Errors
    ///
    /// Returns [`ReferenceFreeFormulaError`] for references, functions, or a
    /// binary operator outside the initial arithmetic subset.
    pub fn validate<Target>(formula: &FormulaAst<Target>) -> Result<(), ReferenceFreeFormulaError> {
        validate_node(formula.root())
    }

    /// Eagerly evaluates one validated reference-free formula tree.
    ///
    /// Spreadsheet errors are values and propagate deterministically. Invalid
    /// numeric results become `#NUM!`, while explicit division by zero becomes
    /// `#DIV/0!`.
    ///
    /// # Errors
    ///
    /// Returns [`ReferenceFreeFormulaError`] when the tree is outside the
    /// initial supported subset.
    pub fn evaluate<Target>(
        formula: &FormulaAst<Target>,
    ) -> Result<ScalarValue, ReferenceFreeFormulaError> {
        Self::validate(formula)?;
        Ok(evaluate_node(formula.root()))
    }
}

fn validate_node<Target>(node: &FormulaNode<Target>) -> Result<(), ReferenceFreeFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_) => Ok(()),
        FormulaNodeKind::Unary { operand, .. } => validate_node(operand),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            if !is_basic_arithmetic(*operator) {
                return Err(ReferenceFreeFormulaError::UnsupportedBinaryOperator {
                    node: node.id(),
                    operator: *operator,
                });
            }
            validate_node(left)?;
            validate_node(right)
        }
        FormulaNodeKind::Function { .. } => {
            Err(ReferenceFreeFormulaError::Function { node: node.id() })
        }
        FormulaNodeKind::Reference(_) => {
            Err(ReferenceFreeFormulaError::Reference { node: node.id() })
        }
    }
}

pub(crate) const fn is_basic_arithmetic(operator: BinaryOperator) -> bool {
    matches!(
        operator,
        BinaryOperator::Add
            | BinaryOperator::Subtract
            | BinaryOperator::Multiply
            | BinaryOperator::Divide
            | BinaryOperator::Power
    )
}

fn evaluate_node<Target>(node: &FormulaNode<Target>) -> ScalarValue {
    match node.kind() {
        FormulaNodeKind::Scalar(value) => value.clone(),
        FormulaNodeKind::Unary { operator, operand } => {
            let value = evaluate_node(operand);
            evaluate_unary(*operator, &value)
        }
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            let left = evaluate_node(left);
            let right = evaluate_node(right);
            evaluate_binary(*operator, &left, &right)
        }
        FormulaNodeKind::Function { .. } | FormulaNodeKind::Reference(_) => {
            ScalarValue::Error(SpreadsheetError::Calculation)
        }
    }
}

pub(crate) fn evaluate_unary(operator: UnaryOperator, value: &ScalarValue) -> ScalarValue {
    let number = match numeric_operand(value) {
        Ok(number) => number,
        Err(error) => return ScalarValue::Error(error),
    };
    let result = match operator {
        UnaryOperator::Positive => number,
        UnaryOperator::Negate => -number,
        UnaryOperator::Percent => number / 100.0,
    };
    numeric_result(result)
}

pub(crate) fn evaluate_binary(
    operator: BinaryOperator,
    left: &ScalarValue,
    right: &ScalarValue,
) -> ScalarValue {
    let left = match numeric_operand(left) {
        Ok(number) => number,
        Err(error) => return ScalarValue::Error(error),
    };
    let right = match numeric_operand(right) {
        Ok(number) => number,
        Err(error) => return ScalarValue::Error(error),
    };
    if operator == BinaryOperator::Divide && right == 0.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    let result = match operator {
        BinaryOperator::Add => left + right,
        BinaryOperator::Subtract => left - right,
        BinaryOperator::Multiply => left * right,
        BinaryOperator::Divide => left / right,
        BinaryOperator::Power => left.powf(right),
        BinaryOperator::Concatenate
        | BinaryOperator::Equal
        | BinaryOperator::NotEqual
        | BinaryOperator::LessThan
        | BinaryOperator::LessThanOrEqual
        | BinaryOperator::GreaterThan
        | BinaryOperator::GreaterThanOrEqual => {
            return ScalarValue::Error(SpreadsheetError::Calculation);
        }
    };
    numeric_result(result)
}

fn numeric_operand(value: &ScalarValue) -> Result<f64, SpreadsheetError> {
    match value {
        ScalarValue::Blank => Ok(0.0),
        ScalarValue::Number(number) => Ok(number.get()),
        ScalarValue::Boolean(value) => Ok(if *value { 1.0 } else { 0.0 }),
        ScalarValue::Text(_) => Err(SpreadsheetError::Value),
        ScalarValue::Error(error) => Err(*error),
    }
}

fn numeric_result(value: f64) -> ScalarValue {
    SpreadsheetNumber::new(value).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}
