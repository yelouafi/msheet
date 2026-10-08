//! Scalar numeric coercion and pure math-function implementations.

use msheet_next_semantics::{ScalarValue, SpreadsheetError};

use super::FormulaArgumentCoercion;
use crate::evaluation::{numeric_operand, numeric_result};

#[derive(Clone, Copy)]
pub(super) enum CoercedArgument {
    Number(f64),
    Integer(i32),
}

pub(super) type ScalarFunctionImplementation = fn(&[CoercedArgument]) -> ScalarValue;

pub(super) const INLINE_ARGUMENT_CAPACITY: usize = 2;

pub(super) enum ScalarArgument {
    Absent,
    Omitted,
    Value(ScalarValue),
}

enum CoercedArguments {
    Inline {
        values: [CoercedArgument; INLINE_ARGUMENT_CAPACITY],
        len: usize,
    },
    Heap(Vec<CoercedArgument>),
}

impl CoercedArguments {
    fn new(
        policies: &[FormulaArgumentCoercion],
        arguments: impl ExactSizeIterator<Item = ScalarArgument>,
    ) -> Result<Self, SpreadsheetError> {
        if arguments.len() <= INLINE_ARGUMENT_CAPACITY {
            let mut values = [CoercedArgument::Number(0.0); INLINE_ARGUMENT_CAPACITY];
            for (index, (policy, argument)) in policies.iter().zip(arguments).enumerate() {
                values[index] = coerce_argument(*policy, &argument)?;
            }
            return Ok(Self::Inline {
                values,
                len: policies.len(),
            });
        }
        policies
            .iter()
            .zip(arguments)
            .map(|(policy, argument)| coerce_argument(*policy, &argument))
            .collect::<Result<Vec<_>, _>>()
            .map(Self::Heap)
    }

    fn as_slice(&self) -> &[CoercedArgument] {
        match self {
            Self::Inline { values, len } => &values[..*len],
            Self::Heap(values) => values,
        }
    }
}

pub(super) fn evaluate_scalar(
    implementation: impl FnOnce(&[CoercedArgument]) -> ScalarValue,
    policies: &[FormulaArgumentCoercion],
    arguments: impl ExactSizeIterator<Item = ScalarArgument>,
) -> ScalarValue {
    let coerced = match CoercedArguments::new(policies, arguments) {
        Ok(coerced) => coerced,
        Err(error) => return ScalarValue::Error(error),
    };
    implementation(coerced.as_slice())
}

fn coerce_argument(
    policy: FormulaArgumentCoercion,
    argument: &ScalarArgument,
) -> Result<CoercedArgument, SpreadsheetError> {
    match policy {
        FormulaArgumentCoercion::NumericScalar => {
            numeric_operand(argument.value().ok_or(SpreadsheetError::Calculation)?)
                .map(CoercedArgument::Number)
        }
        FormulaArgumentCoercion::TruncatedInteger => {
            truncated_integer(argument.value().ok_or(SpreadsheetError::Calculation)?)
                .map(CoercedArgument::Integer)
        }
        FormulaArgumentCoercion::OptionalTruncatedInteger { default } => {
            argument.value().map_or_else(
                || Ok(CoercedArgument::Integer(default)),
                |value| truncated_integer(value).map(CoercedArgument::Integer),
            )
        }
        FormulaArgumentCoercion::OptionalNumericScalar {
            absent_default,
            omitted_default,
        } => match argument {
            ScalarArgument::Absent => Ok(CoercedArgument::Number(f64::from(absent_default))),
            ScalarArgument::Omitted => Ok(CoercedArgument::Number(f64::from(omitted_default))),
            ScalarArgument::Value(value) => numeric_operand(value).map(CoercedArgument::Number),
        },
    }
}

impl ScalarArgument {
    fn value(&self) -> Option<&ScalarValue> {
        match self {
            Self::Value(value) => Some(value),
            Self::Absent | Self::Omitted => None,
        }
    }
}

fn unary_number(arguments: &[CoercedArgument], operation: impl FnOnce(f64) -> f64) -> ScalarValue {
    let [CoercedArgument::Number(argument)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    numeric_result(operation(*argument))
}

pub(super) fn evaluate_abs(arguments: &[CoercedArgument]) -> ScalarValue {
    unary_number(arguments, f64::abs)
}

pub(super) fn evaluate_sign(arguments: &[CoercedArgument]) -> ScalarValue {
    unary_number(arguments, |value| {
        if value < 0.0 {
            -1.0
        } else if value > 0.0 {
            1.0
        } else {
            0.0
        }
    })
}

pub(super) fn evaluate_sqrt(arguments: &[CoercedArgument]) -> ScalarValue {
    let [CoercedArgument::Number(value)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if *value < 0.0 {
        ScalarValue::Error(SpreadsheetError::Number)
    } else {
        numeric_result(value.sqrt())
    }
}

pub(super) fn evaluate_round(arguments: &[CoercedArgument]) -> ScalarValue {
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

pub(super) fn evaluate_int(arguments: &[CoercedArgument]) -> ScalarValue {
    unary_number(arguments, f64::floor)
}

pub(super) fn evaluate_trunc(arguments: &[CoercedArgument]) -> ScalarValue {
    let [
        CoercedArgument::Number(number),
        CoercedArgument::Integer(digits),
    ] = arguments
    else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let Some(shifted) = shift_base_10(*number, *digits) else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    let Some(reverse_digits) = digits.checked_neg() else {
        return ScalarValue::Error(SpreadsheetError::Number);
    };
    shift_base_10(shifted.trunc(), reverse_digits)
        .map_or(ScalarValue::Error(SpreadsheetError::Number), numeric_result)
}

pub(super) fn evaluate_mod(arguments: &[CoercedArgument]) -> ScalarValue {
    let [
        CoercedArgument::Number(number),
        CoercedArgument::Number(divisor),
    ] = arguments
    else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if *divisor == 0.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    numeric_result(number - divisor * (number / divisor).floor())
}

pub(super) fn evaluate_power(arguments: &[CoercedArgument]) -> ScalarValue {
    let [
        CoercedArgument::Number(base),
        CoercedArgument::Number(exponent),
    ] = arguments
    else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if *base == 0.0 && *exponent < 0.0 {
        ScalarValue::Error(SpreadsheetError::DivisionByZero)
    } else {
        numeric_result(base.powf(*exponent))
    }
}

pub(super) fn evaluate_pi(arguments: &[CoercedArgument]) -> ScalarValue {
    if !arguments.is_empty() {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    }
    numeric_result(std::f64::consts::PI)
}

pub(super) fn evaluate_exp(arguments: &[CoercedArgument]) -> ScalarValue {
    unary_number(arguments, f64::exp)
}

pub(super) fn evaluate_ln(arguments: &[CoercedArgument]) -> ScalarValue {
    positive_logarithm(arguments, f64::ln)
}

pub(super) fn evaluate_log10(arguments: &[CoercedArgument]) -> ScalarValue {
    positive_logarithm(arguments, f64::log10)
}

#[allow(
    clippy::float_cmp,
    reason = "LOG treats the exact scalar bases 1 and 10 as semantic cases, not approximate values"
)]
pub(super) fn evaluate_log(arguments: &[CoercedArgument]) -> ScalarValue {
    let [
        CoercedArgument::Number(number),
        CoercedArgument::Number(base),
    ] = arguments
    else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if *number <= 0.0 || *base <= 0.0 {
        return ScalarValue::Error(SpreadsheetError::Number);
    }
    if *base == 1.0 {
        return ScalarValue::Error(SpreadsheetError::DivisionByZero);
    }
    let result = if *base == 10.0 {
        number.log10()
    } else {
        number.log(*base)
    };
    numeric_result(result)
}

fn positive_logarithm(
    arguments: &[CoercedArgument],
    operation: impl FnOnce(f64) -> f64,
) -> ScalarValue {
    let [CoercedArgument::Number(argument)] = arguments else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    if *argument <= 0.0 {
        ScalarValue::Error(SpreadsheetError::Number)
    } else {
        numeric_result(operation(*argument))
    }
}

pub(super) fn truncated_integer(value: &ScalarValue) -> Result<i32, SpreadsheetError> {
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
