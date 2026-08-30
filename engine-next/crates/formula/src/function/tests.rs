use msheet_next_semantics::{ScalarValue, SpreadsheetError, SpreadsheetNumber};

use super::{
    FUNCTIONS, FunctionImplementation, FunctionInput, INLINE_ARGUMENT_CAPACITY, evaluate_function,
    function_metadata,
};
use crate::{FormulaFunctionId, FormulaFunctionReadPolicy, FormulaFunctionVolatility};

fn number(value: f64) -> ScalarValue {
    SpreadsheetNumber::new(value).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}

fn evaluate(
    function_id: FormulaFunctionId,
    arguments: &[ScalarValue],
    random_value: Option<&ScalarValue>,
) -> ScalarValue {
    evaluate_function(function_id, arguments.len(), |input| match input {
        FunctionInput::Argument(index) => arguments.get(index).cloned(),
        FunctionInput::EpochRandom => random_value.cloned(),
    })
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
    assert!(std::ptr::eq(
        rand,
        function_metadata(FormulaFunctionId::RAND).expect("RAND metadata remains registered")
    ));
}

#[test]
fn current_scalar_registry_entries_fit_inline_argument_storage() {
    for function in FUNCTIONS {
        if matches!(&function.implementation, FunctionImplementation::Scalar(_)) {
            assert!(function.metadata.argument_coercions.len() <= INLINE_ARGUMENT_CAPACITY);
        }
    }
}

#[test]
fn registry_dispatches_epoch_random_from_its_function_entry() {
    let expected = number(0.25);

    assert_eq!(
        evaluate(FormulaFunctionId::RAND, &[], Some(&expected)),
        expected
    );
    assert_eq!(
        evaluate(FormulaFunctionId::RAND, &[number(1.0)], None),
        ScalarValue::Error(SpreadsheetError::Calculation)
    );
}

#[test]
fn scalar_math_uses_shared_numeric_coercion_and_errors() {
    assert_eq!(
        evaluate(FormulaFunctionId::ABS, &[number(-2.0)], None),
        number(2.0)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::SIGN, &[number(-0.000_01)], None),
        number(-1.0)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::SQRT, &[number(-16.0)], None),
        ScalarValue::Error(SpreadsheetError::Number)
    );
    assert_eq!(
        evaluate(
            FormulaFunctionId::ABS,
            &[ScalarValue::Text(String::from("not numeric"))],
            None,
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
            evaluate(
                FormulaFunctionId::ROUND,
                &[number(value), number(digits)],
                None,
            ),
            number(expected)
        );
    }
    assert_eq!(
        evaluate(
            FormulaFunctionId::ROUND,
            &[number(1.0), number(f64::from(i32::MIN))],
            None,
        ),
        ScalarValue::Error(SpreadsheetError::Number)
    );
}
