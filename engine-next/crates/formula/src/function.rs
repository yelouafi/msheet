//! Stable function metadata, centralized scalar coercion, and migrated functions.

use msheet_next_semantics::{
    CellAddress, CellRange, ScalarValue, SpreadsheetError, SpreadsheetNumber,
};

use crate::FormulaFunctionId;
use math::{
    ScalarArgument, ScalarFunctionImplementation, evaluate_abs, evaluate_exp, evaluate_int,
    evaluate_ln, evaluate_log, evaluate_log10, evaluate_mod, evaluate_pi, evaluate_power,
    evaluate_round, evaluate_scalar, evaluate_sign, evaluate_sqrt, evaluate_trunc,
};

mod math;

/// Accepted argument-count contract for one function.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionArity {
    /// The invocation must contain exactly this many argument positions.
    Exact(usize),
    /// The invocation accepts every argument count in this inclusive interval.
    Inclusive {
        /// Fewest accepted argument positions.
        minimum: usize,
        /// Most accepted argument positions.
        maximum: usize,
    },
}

impl FormulaFunctionArity {
    pub(crate) const fn accepts(self, actual: usize) -> bool {
        match self {
            Self::Exact(expected) => actual == expected,
            Self::Inclusive { minimum, maximum } => actual >= minimum && actual <= maximum,
        }
    }

    pub(crate) const fn minimum(self) -> usize {
        match self {
            Self::Exact(expected) => expected,
            Self::Inclusive { minimum, .. } => minimum,
        }
    }

    pub(crate) const fn maximum(self) -> usize {
        match self {
            Self::Exact(expected) => expected,
            Self::Inclusive { maximum, .. } => maximum,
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
    /// Apply truncated-integer coercion when present, or use the declared default.
    OptionalTruncatedInteger {
        /// Default used when the argument position is absent or explicitly omitted.
        default: i32,
    },
    /// Apply numeric scalar coercion when present, or use the declared presence-sensitive default.
    OptionalNumericScalar {
        /// Exact integer default used when the argument position is absent.
        absent_default: i32,
        /// Exact integer default used when the argument position is explicitly omitted.
        omitted_default: i32,
    },
}

/// Reference/array acceptance and broadcasting behavior.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum FormulaFunctionShapePolicy {
    /// Arguments and result are scalar; multi-cell references and arrays are unsupported.
    Scalar,
    /// Scalar and bounded reference arguments are accepted; the result is scalar.
    ScalarOrReference,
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
#[derive(Debug, Eq, PartialEq)]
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
    pub const fn id(&self) -> FormulaFunctionId {
        self.id
    }

    /// Returns the locale-neutral canonical display name.
    #[must_use]
    pub const fn canonical_name(&self) -> &'static str {
        self.canonical_name
    }

    /// Returns the accepted argument-count contract.
    #[must_use]
    pub const fn arity(&self) -> FormulaFunctionArity {
        self.arity
    }

    /// Returns how argument expressions are evaluated.
    #[must_use]
    pub const fn argument_evaluation(&self) -> FormulaFunctionArgumentEvaluation {
        self.argument_evaluation
    }

    /// Returns centralized coercion policy in argument order.
    #[must_use]
    pub const fn argument_coercions(&self) -> &'static [FormulaArgumentCoercion] {
        self.argument_coercions
    }

    /// Returns scalar/reference/array acceptance and broadcasting behavior.
    #[must_use]
    pub const fn shape_policy(&self) -> FormulaFunctionShapePolicy {
        self.shape_policy
    }

    /// Returns the result category.
    #[must_use]
    pub const fn return_category(&self) -> FormulaFunctionReturnCategory {
        self.return_category
    }

    /// Returns the function's volatility category.
    #[must_use]
    pub const fn volatility(&self) -> FormulaFunctionVolatility {
        self.volatility
    }

    /// Returns the function's declared workbook-read policy.
    #[must_use]
    pub const fn read_policy(&self) -> FormulaFunctionReadPolicy {
        self.read_policy
    }
}

const NUMERIC: &[FormulaArgumentCoercion] = &[FormulaArgumentCoercion::NumericScalar];
const NUMERIC_AND_DIGITS: &[FormulaArgumentCoercion] = &[
    FormulaArgumentCoercion::NumericScalar,
    FormulaArgumentCoercion::TruncatedInteger,
];
const NUMERIC_AND_OPTIONAL_DIGITS: &[FormulaArgumentCoercion] = &[
    FormulaArgumentCoercion::NumericScalar,
    FormulaArgumentCoercion::OptionalTruncatedInteger { default: 0 },
];
const TWO_NUMERIC: &[FormulaArgumentCoercion] = &[
    FormulaArgumentCoercion::NumericScalar,
    FormulaArgumentCoercion::NumericScalar,
];
const NUMERIC_AND_OPTIONAL_BASE_10: &[FormulaArgumentCoercion] = &[
    FormulaArgumentCoercion::NumericScalar,
    FormulaArgumentCoercion::OptionalNumericScalar {
        absent_default: 10,
        omitted_default: 0,
    },
];

enum FunctionImplementation {
    EpochRandom,
    Scalar(ScalarFunctionImplementation),
    Sum,
}

struct BuiltinFunction {
    metadata: FormulaFunctionMetadata,
    implementation: FunctionImplementation,
}

static FUNCTIONS: &[BuiltinFunction] = &[
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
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
        implementation: FunctionImplementation::EpochRandom,
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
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
        implementation: FunctionImplementation::Scalar(evaluate_abs),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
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
        implementation: FunctionImplementation::Scalar(evaluate_sign),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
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
        implementation: FunctionImplementation::Scalar(evaluate_sqrt),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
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
        implementation: FunctionImplementation::Scalar(evaluate_round),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::INT,
            canonical_name: "INT",
            arity: FormulaFunctionArity::Exact(1),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: NUMERIC,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_int),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::TRUNC,
            canonical_name: "TRUNC",
            arity: FormulaFunctionArity::Inclusive {
                minimum: 1,
                maximum: 2,
            },
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: NUMERIC_AND_OPTIONAL_DIGITS,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_trunc),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::MOD,
            canonical_name: "MOD",
            arity: FormulaFunctionArity::Exact(2),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: TWO_NUMERIC,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_mod),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::POWER,
            canonical_name: "POWER",
            arity: FormulaFunctionArity::Exact(2),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: TWO_NUMERIC,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_power),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::PI,
            canonical_name: "PI",
            arity: FormulaFunctionArity::Exact(0),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: &[],
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::None,
        },
        implementation: FunctionImplementation::Scalar(evaluate_pi),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::EXP,
            canonical_name: "EXP",
            arity: FormulaFunctionArity::Exact(1),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: NUMERIC,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_exp),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::LN,
            canonical_name: "LN",
            arity: FormulaFunctionArity::Exact(1),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: NUMERIC,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_ln),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::LOG10,
            canonical_name: "LOG10",
            arity: FormulaFunctionArity::Exact(1),
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: NUMERIC,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_log10),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::LOG,
            canonical_name: "LOG",
            arity: FormulaFunctionArity::Inclusive {
                minimum: 1,
                maximum: 2,
            },
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: NUMERIC_AND_OPTIONAL_BASE_10,
            shape_policy: FormulaFunctionShapePolicy::Scalar,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Scalar(evaluate_log),
    },
    BuiltinFunction {
        metadata: FormulaFunctionMetadata {
            id: FormulaFunctionId::SUM,
            canonical_name: "SUM",
            arity: FormulaFunctionArity::Inclusive {
                minimum: 0,
                maximum: 255,
            },
            argument_evaluation: FormulaFunctionArgumentEvaluation::Eager,
            argument_coercions: &[],
            shape_policy: FormulaFunctionShapePolicy::ScalarOrReference,
            return_category: FormulaFunctionReturnCategory::Scalar,
            volatility: FormulaFunctionVolatility::NonVolatile,
            read_policy: FormulaFunctionReadPolicy::ArgumentsOnly,
        },
        implementation: FunctionImplementation::Sum,
    },
];

fn builtin_function(function_id: FormulaFunctionId) -> Option<&'static BuiltinFunction> {
    let index = usize::try_from(function_id.token().checked_sub(1)?).ok()?;
    FUNCTIONS
        .get(index)
        .filter(|function| function.metadata.id == function_id)
}

/// Returns complete metadata for an implemented stable function identity.
#[must_use]
pub fn function_metadata(
    function_id: FormulaFunctionId,
) -> Option<&'static FormulaFunctionMetadata> {
    builtin_function(function_id).map(|function| &function.metadata)
}

/// Returns the stable canonical display name of an implemented function.
#[must_use]
pub fn function_name(function_id: FormulaFunctionId) -> Option<&'static str> {
    function_metadata(function_id).map(FormulaFunctionMetadata::canonical_name)
}

pub(crate) enum FunctionInput {
    Argument(usize),
    EpochRandom,
}

/// Lazy formula argument passed to a function implementation.
pub(crate) enum FunctionValue {
    Scalar(ScalarValue),
    Cell(CellAddress),
    Range(CellRange),
}

/// Workbook value boundary used by reference-aware functions.
pub trait FormulaReferenceReader {
    /// Reads one exact cell, returning blank for an empty valid address.
    fn read_cell(&mut self, address: CellAddress) -> Option<ScalarValue>;

    /// Visits only populated values inside a resolved range.
    fn visit_range(&mut self, range: CellRange, visitor: &mut dyn FnMut(&ScalarValue) -> bool);
}

impl<ReadCell> FormulaReferenceReader for ReadCell
where
    ReadCell: FnMut(CellAddress) -> Option<ScalarValue>,
{
    fn read_cell(&mut self, address: CellAddress) -> Option<ScalarValue> {
        self(address)
    }

    fn visit_range(&mut self, _range: CellRange, _visitor: &mut dyn FnMut(&ScalarValue) -> bool) {}
}

pub(crate) fn evaluate_function<Reader: FormulaReferenceReader>(
    function_id: FormulaFunctionId,
    argument_count: usize,
    mut input: impl FnMut(FunctionInput, &mut Reader) -> Option<FunctionValue>,
    reader: &mut Reader,
) -> ScalarValue {
    let Some(function) = builtin_function(function_id) else {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    };
    let metadata = &function.metadata;
    if !metadata.arity.accepts(argument_count) {
        return ScalarValue::Error(SpreadsheetError::Calculation);
    }
    match &function.implementation {
        FunctionImplementation::EpochRandom => input(FunctionInput::EpochRandom, reader)
            .map_or(ScalarValue::Error(SpreadsheetError::Calculation), |value| {
                scalarize(value, reader)
            }),
        FunctionImplementation::Scalar(implementation) => {
            if metadata.argument_coercions.len() != metadata.arity.maximum() {
                return ScalarValue::Error(SpreadsheetError::Calculation);
            }
            let arguments = (0..metadata.argument_coercions.len()).map(|index| {
                let present = index < argument_count;
                let argument = if present {
                    input(FunctionInput::Argument(index), reader)
                } else {
                    None
                };
                scalarize_argument(present, argument, reader)
            });
            evaluate_scalar(implementation, metadata.argument_coercions, arguments)
        }
        FunctionImplementation::Sum => evaluate_sum(argument_count, input, reader),
    }
}

fn scalarize_argument(
    present: bool,
    argument: Option<FunctionValue>,
    reader: &mut impl FormulaReferenceReader,
) -> ScalarArgument {
    if !present {
        return ScalarArgument::Absent;
    }
    match argument {
        None => ScalarArgument::Omitted,
        Some(value) => ScalarArgument::Value(scalarize(value, reader)),
    }
}

fn scalarize(value: FunctionValue, reader: &mut impl FormulaReferenceReader) -> ScalarValue {
    match value {
        FunctionValue::Scalar(value) => value,
        FunctionValue::Cell(address) => reader
            .read_cell(address)
            .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference)),
        FunctionValue::Range(_) => ScalarValue::Error(SpreadsheetError::Value),
    }
}

fn evaluate_sum<Reader: FormulaReferenceReader>(
    argument_count: usize,
    mut input: impl FnMut(FunctionInput, &mut Reader) -> Option<FunctionValue>,
    reader: &mut Reader,
) -> ScalarValue {
    let mut sum = 0.0;
    let mut error = None;
    for index in 0..argument_count {
        let Some(value) = input(FunctionInput::Argument(index), reader) else {
            continue;
        };
        match value {
            FunctionValue::Scalar(value) => add_direct_sum_value(&value, &mut sum, &mut error),
            FunctionValue::Cell(address) => {
                let value = reader
                    .read_cell(address)
                    .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference));
                add_referenced_sum_value(&value, &mut sum, &mut error);
            }
            FunctionValue::Range(range) => reader.visit_range(range, &mut |value| {
                add_referenced_sum_value(value, &mut sum, &mut error);
                error.is_none()
            }),
        }
        if error.is_some() {
            break;
        }
    }
    if let Some(error) = error {
        return ScalarValue::Error(error);
    }
    SpreadsheetNumber::new(sum).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}

fn add_direct_sum_value(value: &ScalarValue, sum: &mut f64, error: &mut Option<SpreadsheetError>) {
    match value {
        ScalarValue::Number(number) => *sum += number.get(),
        ScalarValue::Boolean(value) => *sum += f64::from(u8::from(*value)),
        ScalarValue::Error(value) => *error = Some(*value),
        ScalarValue::Blank | ScalarValue::Text(_) => {}
    }
}

fn add_referenced_sum_value(
    value: &ScalarValue,
    sum: &mut f64,
    error: &mut Option<SpreadsheetError>,
) {
    match value {
        ScalarValue::Number(number) => *sum += number.get(),
        ScalarValue::Error(value) => *error = Some(*value),
        ScalarValue::Blank | ScalarValue::Text(_) | ScalarValue::Boolean(_) => {}
    }
}

#[cfg(test)]
mod tests;
