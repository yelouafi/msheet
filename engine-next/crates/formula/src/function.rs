//! Stable function metadata, centralized scalar coercion, and migrated functions.

use msheet_next_semantics::{ScalarValue, SpreadsheetError};

use crate::FormulaFunctionId;
use crate::evaluation::{numeric_operand, numeric_result};

/// Exact accepted argument-count contract for one function.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionArity {
    /// The invocation must contain exactly this many argument positions.
    Exact(usize),
}

impl FormulaFunctionArity {
    pub(crate) const fn accepts(self, actual: usize) -> bool {
        match self {
            Self::Exact(expected) => actual == expected,
        }
    }

    pub(crate) const fn exact(self) -> usize {
        match self {
            Self::Exact(expected) => expected,
        }
    }
}

/// Evaluation timing of a function's arguments.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionArgumentEvaluation {
    /// Every argument expression is evaluated before function dispatch.
    Eager,
}

/// Scalar coercion required at one argument position.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaArgumentCoercion {
    /// Accept a scalar number, blank, or Boolean and coerce it to a number.
    NumericScalar,
    /// Apply numeric scalar coercion, then truncate toward zero to an integer.
    TruncatedInteger,
}

/// Reference/array acceptance and broadcasting behavior.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionShapePolicy {
    /// Arguments and result are scalar; multi-cell references and arrays are unsupported.
    Scalar,
}

/// Category of value returned by a function.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionReturnCategory {
    /// The function returns one scalar value.
    Scalar,
}

/// Recalculation behavior of a function.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionVolatility {
    /// The result depends only on argument values.
    NonVolatile,
    /// The result depends on explicit calculation-epoch input.
    Volatile,
}

/// Workbook-read policy visible to dependency discovery.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionReadPolicy {
    /// The function reads no workbook state.
    None,
    /// The function observes only the values supplied by its evaluated arguments.
    ArgumentsOnly,
}

/// Complete stable metadata for one implemented formula function.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct FormulaFunctionMetadata {
    id: FormulaFunctionId,
    canonical_name: &'static str,
    arity: FormulaFunctionArity,
    argument_evaluation: FormulaFunctionArgumentEvaluation,
    argument_coercions: &'static [FormulaArgumentCoercion],
    shape_policy: FormulaFunctionShapePolicy,
    return_category: FormulaFunctionReturnCategory,
    volatility: FormulaFunctionVolatility,
    read_policy: FormulaFunctionReadPolicy,
}

impl FormulaFunctionMetadata {
    /// Returns the durable semantic function identity.
    #[must_use]
    pub const fn id(self) -> FormulaFunctionId {
        self.id
    }

    /// Returns the locale-neutral canonical display name.
    #[must_use]
    pub const fn canonical_name(self) -> &'static str {
        self.canonical_name
    }

    /// Returns the accepted argument-count contract.
    #[must_use]
    pub const fn arity(self) -> FormulaFunctionArity {
        self.arity
    }

    /// Returns how argument expressions are evaluated.
    #[must_use]
    pub const fn argument_evaluation(self) -> FormulaFunctionArgumentEvaluation {
        self.argument_evaluation
    }

    /// Returns centralized coercion policy in argument order.
    #[must_use]
    pub const fn argument_coercions(self) -> &'static [FormulaArgumentCoercion] {
        self.argument_coercions
    }

    /// Returns scalar/reference/array acceptance and broadcasting behavior.
    #[must_use]
    pub const fn shape_policy(self) -> FormulaFunctionShapePolicy {
        self.shape_policy
    }

    /// Returns the result category.
    #[must_use]
    pub const fn return_category(self) -> FormulaFunctionReturnCategory {
        self.return_category
    }

    /// Returns the function's volatility category.
    #[must_use]
    pub const fn volatility(self) -> FormulaFunctionVolatility {
        self.volatility
    }

    /// Returns the function's declared workbook-read policy.
    #[must_use]
    pub const fn read_policy(self) -> FormulaFunctionReadPolicy {
        self.read_policy
    }
}

const NUMERIC: &[FormulaArgumentCoercion] = &[FormulaArgumentCoercion::NumericScalar];
const NUMERIC_AND_DIGITS: &[FormulaArgumentCoercion] = &[
    FormulaArgumentCoercion::NumericScalar,
    FormulaArgumentCoercion::TruncatedInteger,
];

const FUNCTIONS: &[FormulaFunctionMetadata] = &[
    FormulaFunctionMetadata {
        id: FormulaFunctionId::RAND,
        canonical_name: "RAND",
        arity: FormulaFunctionArity::Exact(0),
        argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
        argument_coercions: &[],
        shape_policy: FormulaFunctionShapePolicy::Scalar,
        return_category: FormulaFunctionReturnCategory::Scalar,
        volatility: FormulaFunctionVolatility::Volatile,
        read_policy: FormulaFunctionReadPolicy::None,
    },
    FormulaFunctionMetadata {
        id: FormulaFunctionId::ABS,
        canonical_name: "ABS",
        arity: FormulaFunctionArity::Exact(1),
        argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
        argument_coercions: NUMERIC,
        shape_policy: FormulaFunctionShapePolicy::Scalar,
        return_category: FormulaFunctionReturnCategory::Scalar,
        volatility: FormulaFunctionVolatility::NonVolatile,
        read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
    },
    FormulaFunctionMetadata {
        id: FormulaFunctionId::SIGN,
        canonical_name: "SIGN",
        arity: FormulaFunctionArity::Exact(1),
        argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
        argument_coercions: NUMERIC,
        shape_policy: FormulaFunctionShapePolicy::Scalar,
        return_category: FormulaFunctionReturnCategory::Scalar,
        volatility: FormulaFunctionVolatility::NonVolatile,
        read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
    },
    FormulaFunctionMetadata {
        id: FormulaFunctionId::SQRT,
        canonical_name: "SQRT",
        arity: FormulaFunctionArity::Exact(1),
        argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
        argument_coercions: NUMERIC,
        shape_policy: FormulaFunctionShapePolicy::Scalar,
        return_category: FormulaFunctionReturnCategory::Scalar,
        volatility: FormulaFunctionVolatility::NonVolatile,
        read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
    },
    FormulaFunctionMetadata {
        id: FormulaFunctionId::ROUND,
        canonical_name: "ROUND",
        arity: FormulaFunctionArity::Exact(2),
        argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
        argument_coercions: NUMERIC_AND_DIGITS,
        shape_policy: FormulaFunctionShapePolicy::Scalar,
        return_category: FormulaFunctionReturnCategory::Scalar,
        volatility: FormulaFunctionVolatility::NonVolatile,
        read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
    },
];

/// Returns complete metadata for an implemented stable function identity.
#[must_use]
pub fn function_metadata(function_id: FormulaFunctionId) -> Option<FormulaFunctionMetadata> {
    FUNCTIONS
        .iter()
        .copied()
        .find(|metadata| metadata.id == function_id)
}

/// Returns the stable canonical display name of an implemented function.
#[must_use]
pub fn function_name(function_id: FormulaFunctionId) -> Option<&'static str> {
    function_metadata(function_id).map(FormulaFunctionMetadata::canonical_name)
}

pub(crate) fn evaluate_scalar_function(
    function_id: FormulaFunctionId,
    arguments: &[ScalarValue],
) -> ScalarValue {
    let Some(metadata) = function_metadata(function_id) else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if metadata.argument_coercions.len() != arguments.len() {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    }
    let coerced = metadata
        .argument_coercions
        .iter()
        .zip(arguments)
        .map(|(policy, argument)| coerce_argument(*policy, argument))
        .collect::<Result<Vec<_>, _>>();
    let coerced = match coerced {
        Ok(coerced) => coerced,
        Err(error) => return ScalarValue::Error(error),
    };
    if function_id == FormulaFunctionId::ABS {
        return unary_number(&coerced, f64::abs);
    }
    if function_id == FormulaFunctionId::SIGN {
        return unary_number(&coerced, |value| {
            if value < 0.0 {
                -1.0
            } else if value > 0.0 {
                1.0
            } else {
                0.0
            }
        });
    }
    if function_id == FormulaFunctionId::SQRT {
        return evaluate_sqrt(&coerced);
    }
    if function_id == FormulaFunctionId::ROUND {
        return evaluate_round(&coerced);
    }
    ScalarValue::Error(SpreadsheetError::Calculation)
}

#[derive(Clone, Copy)]
enum CoercedArgument {
    Number(f64),
    Integer(i32),
}

fn coerce_argument(
    policy: FormulaArgumentCoercion,
    value: &ScalarValue,
) -> Result<CoercedArgument, SpreadsheetError> {
    match policy {
        FormulaArgumentCoercion::NumericScalar => {
            numeric_operand(value).map(CoercedArgument::Number)
        }
        FormulaArgumentCoercion::TruncatedInteger => {
            truncated_integer(value).map(CoercedArgument::Integer)
        }
    }
}

fn unary_number(arguments: &[CoercedArgument], operation: impl FnOnce(f64) -> f64) -> ScalarValue {
    let [CoercedArgument::Number(argument)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    numeric_result(operation(*argument))
}

fn evaluate_sqrt(arguments: &[CoercedArgument]) -> ScalarValue {
    let [CoercedArgument::Number(value)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if *value < 0.0 {
        ScalarValue::Error(SpreadsheetError::Number)
    } else {
        numeric_result(value.sqrt())
    }
}

fn evaluate_round(arguments: &[CoercedArgument]) -> ScalarValue {
    let [
        CoercedArgument::Number(number),
        CoercedArgument::Integer(digits),
    ] = arguments
    else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let Some(shifted) = shift_base_10(number.abs(), *digits) else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    let Some(reverse_digits) = digits.checked_neg() else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    let rounded = shifted.round().copysign(*number);
    shift_base_10(rounded, reverse_digits)
        .map_or(ScalarValue::Error(SpreadsheetError::Number), numeric_result)
}

fn truncated_integer(value: &ScalarValue) -> Result<i32, SpreadsheetError> {
    let value = numeric_operand(value)?.trunc();
    if value < f64::from(i32::MIN) || value > f64::from(i32::MAX) {
        return Err(SpreadsheetError::Number);
    }
    #[allow(
        clippy::cast_possible_truncation,
        reason = "the finite truncated value is range-checked against i32 immediately above"
    )]
    Ok(value as i32)
}

fn shift_base_10(value: f64, exponent: i32) -> Option<f64> {
    if value == 0.0 {
        return Some(value);
    }
    let spelling = value.to_string();
    let (mantissa, source_exponent) = match spelling.split_once(['e', 'E']) {
        Some((mantissa, exponent)) => (mantissa, exponent.parse::<i32>().ok()?),
        None => (spelling.as_str(), 0_i32),
    };
    let target_exponent = source_exponent.checked_add(exponent)?;
    let shifted = format!("{mantissa}e{target_exponent}")
        .parse::<f64>()
        .ok()?;
    shifted.is_finite().then_some(shifted)
}

#[cfg(test)]
mod tests;
