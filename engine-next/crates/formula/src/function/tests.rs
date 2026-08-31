use msheet_next_semantics::{ScalarValue, SpreadsheetError, SpreadsheetNumber};

use super::math::INLINE_ARGUMENT_CAPACITY;
use super::{
    FUNCTIONS, FunctionImplementation, FunctionInput, FunctionValue, evaluate_function,
    function_metadata, function_name, scalarize,
};
use crate::FormulaFunctionArity;
use crate::{
    FormulaFunctionId, FormulaFunctionReadPolicy, FormulaFunctionReturnCategory,
    FormulaFunctionShapePolicy, FormulaFunctionVolatility,
};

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
    evaluate_inputs(function_id, arguments.len(), |input| match input {
        FunctionInput::Argument(index) => arguments.get(index).cloned(),
        FunctionInput::EpochRandom => random_value.cloned(),
    })
}

fn evaluate_inputs(
    function_id: FormulaFunctionId,
    argument_count: usize,
    mut input: impl FnMut(FunctionInput) -> Option<ScalarValue>,
) -> ScalarValue {
    let mut reader = |_| Some(ScalarValue::Blank);
    let value = evaluate_function(
        function_id,
        argument_count,
        |request, _| input(request).map(FunctionValue::Scalar),
        &mut reader,
    );
    scalarize(value, &mut reader)
}

#[test]
fn metadata_declares_reads_and_volatility_explicitly() {
    let rand = function_metadata(FormulaFunctionId::RAND).expect("RAND metadata exists");
    let abs = function_metadata(FormulaFunctionId::ABS).expect("ABS metadata exists");
    let trunc = function_metadata(FormulaFunctionId::TRUNC).expect("TRUNC metadata exists");
    let log = function_metadata(FormulaFunctionId::LOG).expect("LOG metadata exists");
    let sum = function_metadata(FormulaFunctionId::SUM).expect("SUM metadata exists");
    let index = function_metadata(FormulaFunctionId::INDEX).expect("INDEX metadata exists");
    let exact_match = function_metadata(FormulaFunctionId::MATCH).expect("MATCH metadata exists");

    assert_eq!(rand.volatility(), FormulaFunctionVolatility::Volatile);
    assert_eq!(rand.read_policy(), FormulaFunctionReadPolicy::None);
    assert_eq!(abs.volatility(), FormulaFunctionVolatility::NonVolatile);
    assert_eq!(abs.read_policy(), FormulaFunctionReadPolicy::ArgumentsOnly);
    assert_eq!(
        trunc.arity(),
        FormulaFunctionArity::Inclusive {
            minimum: 1,
            maximum: 2,
        }
    );
    assert_eq!(
        log.arity(),
        FormulaFunctionArity::Inclusive {
            minimum: 1,
            maximum: 2,
        }
    );
    assert_eq!(
        sum.arity(),
        FormulaFunctionArity::Inclusive {
            minimum: 0,
            maximum: 255,
        }
    );
    assert_eq!(
        index.arity(),
        FormulaFunctionArity::Inclusive {
            minimum: 2,
            maximum: 3,
        }
    );
    assert_eq!(
        index.shape_policy(),
        FormulaFunctionShapePolicy::ScalarOrReference
    );
    assert_eq!(
        index.return_category(),
        FormulaFunctionReturnCategory::Reference
    );
    assert_eq!(function_name(FormulaFunctionId::INDEX), Some("INDEX"));
    assert_eq!(exact_match.arity(), FormulaFunctionArity::Exact(3));
    assert_eq!(
        exact_match.shape_policy(),
        FormulaFunctionShapePolicy::ScalarOrReference
    );
    assert_eq!(
        exact_match.return_category(),
        FormulaFunctionReturnCategory::Scalar
    );
    assert_eq!(function_name(FormulaFunctionId::MATCH), Some("MATCH"));
    for function_id in [
        FormulaFunctionId::COUNT,
        FormulaFunctionId::COUNTA,
        FormulaFunctionId::MIN,
        FormulaFunctionId::MAX,
        FormulaFunctionId::AVERAGE,
    ] {
        assert_eq!(
            function_metadata(function_id)
                .expect("aggregate metadata exists")
                .arity(),
            FormulaFunctionArity::Inclusive {
                minimum: 1,
                maximum: 255,
            }
        );
    }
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

#[test]
fn scalar_integer_remainder_and_power_family_matches_documented_cases() {
    for (function_id, value, expected) in [
        (FormulaFunctionId::INT, 8.9, 8.0),
        (FormulaFunctionId::INT, -8.9, -9.0),
        (FormulaFunctionId::TRUNC, 8.9, 8.0),
        (FormulaFunctionId::TRUNC, -8.9, -8.0),
    ] {
        assert_eq!(
            evaluate(function_id, &[number(value)], None),
            number(expected)
        );
    }
    for (number_value, divisor, expected) in [
        (3.0, 2.0, 1.0),
        (-3.0, 2.0, 1.0),
        (3.0, -2.0, -1.0),
        (-3.0, -2.0, -1.0),
    ] {
        assert_eq!(
            evaluate(
                FormulaFunctionId::MOD,
                &[number(number_value), number(divisor)],
                None,
            ),
            number(expected)
        );
    }
    assert_eq!(
        evaluate(FormulaFunctionId::MOD, &[number(5.0), number(0.0)], None),
        ScalarValue::Error(SpreadsheetError::DivisionByZero)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::POWER, &[number(2.0), number(10.0)], None,),
        number(1024.0)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::POWER, &[number(-1.0), number(0.5)], None,),
        ScalarValue::Error(SpreadsheetError::Number)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::POWER, &[number(0.0), number(-1.0)], None,),
        ScalarValue::Error(SpreadsheetError::DivisionByZero)
    );
    assert_eq!(
        evaluate(
            FormulaFunctionId::POWER,
            &[number(10.0), number(400.0)],
            None,
        ),
        ScalarValue::Error(SpreadsheetError::Number)
    );
}

#[test]
fn trunc_defaults_optional_digits_and_truncates_them_toward_zero() {
    assert_eq!(
        evaluate_inputs(FormulaFunctionId::TRUNC, 1, |input| match input {
            FunctionInput::Argument(0) => Some(number(2.5678)),
            FunctionInput::Argument(_) | FunctionInput::EpochRandom => None,
        }),
        number(2.0)
    );
    assert_eq!(
        evaluate_inputs(FormulaFunctionId::TRUNC, 2, |input| match input {
            FunctionInput::Argument(0) => Some(number(31_415.926_54)),
            FunctionInput::Argument(1) => Some(number(-2.9)),
            FunctionInput::Argument(_) | FunctionInput::EpochRandom => None,
        }),
        number(31_400.0)
    );
    assert_eq!(
        evaluate_inputs(FormulaFunctionId::TRUNC, 2, |input| match input {
            FunctionInput::Argument(0) => Some(number(-8.9)),
            FunctionInput::Argument(_) | FunctionInput::EpochRandom => None,
        }),
        number(-8.0)
    );
}

#[test]
fn exponential_and_logarithm_family_matches_documented_scalar_cases() {
    assert_eq!(
        evaluate(FormulaFunctionId::PI, &[], None),
        number(std::f64::consts::PI)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::EXP, &[number(2.0)], None),
        number(2.0_f64.exp())
    );
    assert_eq!(
        evaluate(FormulaFunctionId::LN, &[number(2.0_f64.exp())], None),
        number(2.0)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::LOG10, &[number(100_000.0)], None),
        number(5.0)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::LOG, &[number(8.0), number(2.0)], None,),
        number(3.0)
    );
    assert_eq!(
        evaluate(FormulaFunctionId::LOG, &[number(8.0), number(0.5)], None,),
        number(-3.0)
    );
    for (function_id, value) in [
        (FormulaFunctionId::LN, 0.0),
        (FormulaFunctionId::LOG10, -1.0),
    ] {
        assert_eq!(
            evaluate(function_id, &[number(value)], None),
            ScalarValue::Error(SpreadsheetError::Number)
        );
    }
    assert_eq!(
        evaluate(FormulaFunctionId::LOG, &[number(10.0), number(1.0)], None,),
        ScalarValue::Error(SpreadsheetError::DivisionByZero)
    );
    for (number_value, base) in [(0.0, 10.0), (10.0, 0.0), (10.0, -2.0)] {
        assert_eq!(
            evaluate(
                FormulaFunctionId::LOG,
                &[number(number_value), number(base)],
                None,
            ),
            ScalarValue::Error(SpreadsheetError::Number)
        );
    }
    assert_eq!(
        evaluate(FormulaFunctionId::EXP, &[number(1000.0)], None),
        ScalarValue::Error(SpreadsheetError::Number)
    );
}

#[test]
fn log_distinguishes_an_absent_base_from_an_explicitly_omitted_base() {
    assert_eq!(
        evaluate_inputs(FormulaFunctionId::LOG, 1, |input| match input {
            FunctionInput::Argument(0) => Some(number(1000.0)),
            FunctionInput::Argument(_) | FunctionInput::EpochRandom => None,
        }),
        number(3.0)
    );
    assert_eq!(
        evaluate_inputs(FormulaFunctionId::LOG, 2, |input| match input {
            FunctionInput::Argument(0) => Some(number(1000.0)),
            FunctionInput::Argument(_) | FunctionInput::EpochRandom => None,
        }),
        ScalarValue::Error(SpreadsheetError::Number)
    );
}

#[test]
fn sum_accepts_zero_arguments_and_returns_zero() {
    assert_eq!(evaluate(FormulaFunctionId::SUM, &[], None), number(0.0));
}
