use msheet_next_semantics::{ScalarValue, SpreadsheetError, SpreadsheetNumber};

use super::{evaluate_scalar_function, function_metadata};
use crate::{FormulaFunctionId, FormulaFunctionReadPolicy, FormulaFunctionVolatility};

fn number(value: f64) -> ScalarValue {
    SpreadsheetNumber::new(value).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}

#[test]
fn metadata_declares_reads_and_volatility_explicitly() {
    let rand = function_metadata(FormulaFunctionId::RAND).expect("RAND metadata exists");
    let abs = function_metadata(FormulaFunctionId::ABS).expect("ABS metadata exists");

    assert_eq!(rand.volatility(), FormulaFunctionVolatility::Volatile);
    assert_eq!(rand.read_policy(), FormulaFunctionReadPolicy::None);
    assert_eq!(abs.volatility(), FormulaFunctionVolatility::NonVolatile);
    assert_eq!(abs.read_policy(), FormulaFunctionReadPolicy::ArgumentsOnly);
    assert!(function_metadata(FormulaFunctionId::new(99).expect("fixture ID")).is_none());
}

#[test]
fn scalar_math_uses_shared_numeric_coercion_and_errors() {
    assert_eq!(
        evaluate_scalar_function(FormulaFunctionId::ABS, &[number(-2.0)]),
        number(2.0)
    );
    assert_eq!(
        evaluate_scalar_function(FormulaFunctionId::SIGN, &[number(-0.000_01)]),
        number(-1.0)
    );
    assert_eq!(
        evaluate_scalar_function(FormulaFunctionId::SQRT, &[number(-16.0)]),
        ScalarValue::Error(SpreadsheetError::Number)
    );
    assert_eq!(
        evaluate_scalar_function(
            FormulaFunctionId::ABS,
            &[ScalarValue::Text(String::from("not numeric"))]
        ),
        ScalarValue::Error(SpreadsheetError::Value)
    );
}

#[test]
fn round_matches_documented_half_away_examples() {
    for (value, digits, expected) in [
        (2.15, 1.0, 2.2),
        (2.149, 1.0, 2.1),
        (-1.475, 2.0, -1.48),
        (21.5, -1.0, 20.0),
        (626.3, -3.0, 1000.0),
        (-50.55, -2.0, -100.0),
        (1.005, 2.0, 1.01),
    ] {
        assert_eq!(
            evaluate_scalar_function(FormulaFunctionId::ROUND, &[number(value), number(digits)]),
            number(expected)
        );
    }
    assert_eq!(
        evaluate_scalar_function(
            FormulaFunctionId::ROUND,
            &[number(1.0), number(f64::from(i32::MIN))]
        ),
        ScalarValue::Error(SpreadsheetError::Number)
    );
}
