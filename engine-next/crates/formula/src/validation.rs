//! Validation boundary for the active reference-kernel subset.

use std::fmt;

use crate::evaluation::is_basic_arithmetic;
use crate::{
    FormulaArgument, FormulaFunctionId, FormulaFunctionShapePolicy, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedFormula, ParsedReference, StructuredReferenceKind, function_metadata,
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
    /// A function position that requires a direct reference received another expression shape.
    DirectReferenceFunctionArgumentRequired {
        /// Occurrence containing the invocation.
        node: FormulaNodeId,
        /// Stable identity of the invoked function.
        function_id: FormulaFunctionId,
        /// Zero-based argument position that requires a direct reference.
        argument_index: usize,
    },
    /// The binary operator is outside the arithmetic subset.
    UnsupportedBinaryOperator {
        /// Occurrence containing the operator.
        node: FormulaNodeId,
        /// Unsupported locale-neutral operator.
        operator: crate::BinaryOperator,
    },
    /// A bounded range appeared outside a reference-aware function argument.
    UnsupportedRangeReference {
        /// Occurrence containing the range.
        node: FormulaNodeId,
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
        validate_node(formula.root(), false)
    }
}

fn validate_node(
    node: &FormulaNode<ParsedReference>,
    allow_range: bool,
) -> Result<(), ReferenceKernelFormulaError> {
    match node.kind() {
        FormulaNodeKind::Scalar(_)
        | FormulaNodeKind::Reference(ParsedReference::Cell(_) | ParsedReference::Name(_)) => Ok(()),
        FormulaNodeKind::Reference(ParsedReference::Structured(reference))
            if reference.kind() == StructuredReferenceKind::CurrentRow =>
        {
            Ok(())
        }
        FormulaNodeKind::Reference(ParsedReference::Range(_)) if allow_range => Ok(()),
        FormulaNodeKind::Reference(ParsedReference::Structured(reference))
            if allow_range && reference.kind() == StructuredReferenceKind::Column =>
        {
            Ok(())
        }
        FormulaNodeKind::Reference(ParsedReference::Range(_) | ParsedReference::Structured(_)) => {
            Err(ReferenceKernelFormulaError::UnsupportedRangeReference { node: node.id() })
        }
        FormulaNodeKind::Unary { operand, .. } => validate_node(operand, false),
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
            validate_node(left, false)?;
            validate_node(right, false)
        }
        FormulaNodeKind::Function {
            function_id,
            arguments,
        } => {
            let arity =
                validate_reference_kernel_function(node.id(), *function_id, arguments.len())?;
            validate_function_argument_shapes(node.id(), *function_id, arguments)?;
            let function_accepts_range = function_metadata(*function_id).is_some_and(|metadata| {
                metadata.shape_policy() == FormulaFunctionShapePolicy::ScalarOrReference
            });
            for (argument_index, argument) in arguments.iter().enumerate() {
                match argument {
                    FormulaArgument::Expression(expression) => {
                        let direct_range = is_direct_range(expression);
                        let range_position_is_supported = match *function_id {
                            FormulaFunctionId::INDEX => argument_index == 0,
                            FormulaFunctionId::MATCH => argument_index == 1,
                            _ => true,
                        };
                        validate_node(
                            expression,
                            function_accepts_range && range_position_is_supported && direct_range,
                        )?;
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

fn is_direct_range(node: &FormulaNode<ParsedReference>) -> bool {
    match node.kind() {
        FormulaNodeKind::Reference(ParsedReference::Range(_)) => true,
        FormulaNodeKind::Reference(ParsedReference::Structured(reference)) => {
            reference.kind() == StructuredReferenceKind::Column
        }
        FormulaNodeKind::Scalar(_)
        | FormulaNodeKind::Unary { .. }
        | FormulaNodeKind::Binary { .. }
        | FormulaNodeKind::Function { .. }
        | FormulaNodeKind::Reference(ParsedReference::Cell(_) | ParsedReference::Name(_)) => false,
    }
}

fn validate_function_argument_shapes(
    node: FormulaNodeId,
    function_id: FormulaFunctionId,
    arguments: &[FormulaArgument<ParsedReference>],
) -> Result<(), ReferenceKernelFormulaError> {
    let required_reference = match function_id {
        FormulaFunctionId::INDEX => Some(0),
        FormulaFunctionId::MATCH => Some(1),
        _ => None,
    };
    let Some(argument_index) = required_reference else {
        return Ok(());
    };
    match arguments.get(argument_index) {
        Some(FormulaArgument::Expression(expression))
            if matches!(expression.kind(), FormulaNodeKind::Reference(_)) =>
        {
            Ok(())
        }
        Some(FormulaArgument::Omitted) | None => Err(
            ReferenceKernelFormulaError::MissingRequiredFunctionArgument {
                node,
                function_id,
                argument_index,
            },
        ),
        Some(FormulaArgument::Expression(_)) => Err(
            ReferenceKernelFormulaError::DirectReferenceFunctionArgumentRequired {
                node,
                function_id,
                argument_index,
            },
        ),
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
