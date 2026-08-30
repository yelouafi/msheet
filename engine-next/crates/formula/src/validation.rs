//! Validation boundary for the active reference-kernel subset.

use std::fmt;

use crate::evaluation::is_basic_arithmetic;
use crate::{
    FormulaArgument, FormulaFunctionId, FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula,
    function_metadata,
};

/// Formula shape excluded from the active reference-kernel subset.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ReferenceKernelFormulaError {
    /// A function is outside the selected validation subset.
    Function {
        /// Occurrence containing the invocation.
        node: FormulaNodeId,
        /// Stable identity outside the accepted subset.
        function_id: FormulaFunctionId,
    },
    /// A supported function received the wrong number of arguments.
    InvalidFunctionArity {
        /// Occurrence containing the invocation.
        node: FormulaNodeId,
        /// Stable identity of the invoked function.
        function_id: FormulaFunctionId,
        /// Argument-count contract accepted by the function.
        expected: crate::FormulaFunctionArity,
        /// Supplied argument count, including omitted positions.
        actual: usize,
    },
    /// A required argument position was explicitly omitted.
    MissingRequiredFunctionArgument {
        /// Occurrence containing the invocation.
        node: FormulaNodeId,
        /// Stable identity of the invoked function.
        function_id: FormulaFunctionId,
        /// Zero-based omitted argument position.
        argument_index: usize,
    },
    /// The binary operator is outside the arithmetic subset.
    UnsupportedBinaryOperator {
        /// Occurrence containing the operator.
        node: FormulaNodeId,
        /// Unsupported locale-neutral operator.
        operator: crate::BinaryOperator,
    },
}

impl fmt::Display for ReferenceKernelFormulaError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "unsupported reference-kernel formula: {self:?}")
    }
}

impl std::error::Error for ReferenceKernelFormulaError {}

/// Validator for the complete formula subset accepted by the active kernel.
#[derive(Clone, Copy, Debug, Default)]
pub struct ReferenceKernelFormulaValidator;

impl ReferenceKernelFormulaValidator {
    /// Validates direct references, arithmetic, and registered functions.
    ///
    /// # Errors
    ///
    /// Returns [`ReferenceKernelFormulaError`] for unsupported operators,
    /// functions, invalid arity, or omitted required arguments.
    pub fn validate_parsed(formula: &ParsedFormula) -> Result<(), ReferenceKernelFormulaError> {
        validate_node(formula.root(), &validate_reference_kernel_function)
    }
}

fn validate_node<Target>(
    node: &FormulaNode<Target>,
    validate_function: &impl Fn(
        FormulaNodeId,
        FormulaFunctionId,
        usize,
    ) -> Result<crate::FormulaFunctionArity, ReferenceKernelFormulaError>,
) -> Result<(), ReferenceKernelFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_) | FormulaNodeKind::Reference(_) => Ok(()),
        FormulaNodeKind::Unary { operand, .. } => validate_node(operand, validate_function),
        FormulaNodeKind::Binary {
            operator,
            left,
            right,
        } => {
            if !is_basic_arithmetic(*operator) {
                return Err(ReferenceKernelFormulaError::UnsupportedBinaryOperator {
                    node: node.id(),
                    operator: *operator,
                });
            }
            validate_node(left, validate_function)?;
            validate_node(right, validate_function)
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            let arity = validate_function(node.id(), *function_id, arguments.len())?;
            for (argument_index, argument) in arguments.iter().enumerate() {
                match argument {
                    FormulaArgument::Expression(expression) => {
                        validate_node(expression, validate_function)?;
                    }
                    FormulaArgument::Omitted if argument_index < arity.minimum() => {
                        return Err(
                            ReferenceKernelFormulaError::MissingRequiredFunctionArgument {
                                node: node.id(),
                                function_id: *function_id,
                                argument_index,
                            },
                        );
                    }
                    FormulaArgument::Omitted => {}
                }
            }
            Ok(())
        }
    }
}

const fn reject_function(
    node: FormulaNodeId,
    function_id: FormulaFunctionId,
    _argument_count: usize,
) -> Result<crate::FormulaFunctionArity, ReferenceKernelFormulaError> {
    Err(ReferenceKernelFormulaError::Function { node, function_id })
}

fn validate_reference_kernel_function(
    node: FormulaNodeId,
    function_id: FormulaFunctionId,
    argument_count: usize,
) -> Result<crate::FormulaFunctionArity, ReferenceKernelFormulaError> {
    let Some(metadata) = function_metadata(function_id) else {
        return reject_function(node, function_id, argument_count);
    };
    if metadata.arity().accepts(argument_count) {
        Ok(metadata.arity())
    } else {
        Err(ReferenceKernelFormulaError::InvalidFunctionArity {
            node,
            function_id,
            expected: metadata.arity(),
            actual: argument_count,
        })
    }
}
