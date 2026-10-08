//! Shared scalar arithmetic for formula evaluation.

use msheet_next_semantics::{ScalarValue, SpreadsheetError, SpreadsheetNumber};

use crate::{BinaryOperator, UnaryOperator};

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

pub(crate) fn numeric_operand(value: &ScalarValue) -> Result<f64, SpreadsheetError> {
    match value {
        ScalarValue::Blank => Ok(0.0),
        ScalarValue::Number(number) => Ok(number.get()),
        ScalarValue::Boolean(value) => Ok(if *value { 1.0 } else { 0.0 }),
        ScalarValue::Text(_) => Err(SpreadsheetError::Value),
        ScalarValue::Error(error) => Err(*error),
    }
}

pub(crate) fn numeric_result(value: f64) -> ScalarValue {
    SpreadsheetNumber::new(value).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}
