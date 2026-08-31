//! Literal exact-mode `MATCH` over one bounded lookup vector.

use msheet_next_semantics::{
    CellAddress, CellRange, ScalarValue, SpreadsheetError, SpreadsheetNumber,
};

use super::wildcard::WildcardPattern;
use super::{FormulaReferenceReader, FunctionInput, FunctionValue, scalarize};
use crate::evaluation::numeric_operand;

enum ExactMatcher {
    Never,
    Number(SpreadsheetNumber),
    Text(WildcardPattern),
    Boolean(bool),
}

impl ExactMatcher {
    fn new(lookup_value: &ScalarValue) -> Self {
        match lookup_value {
            ScalarValue::Blank | ScalarValue::Error(_) => Self::Never,
            ScalarValue::Number(number) => Self::Number(*number),
            ScalarValue::Text(text) => Self::Text(WildcardPattern::compile(text)),
            ScalarValue::Boolean(value) => Self::Boolean(*value),
        }
    }

    fn matches(&mut self, candidate: &ScalarValue) -> bool {
        match (self, candidate) {
            (Self::Number(left), ScalarValue::Number(right)) => left == right,
            (Self::Text(pattern), ScalarValue::Text(candidate)) => pattern.matches(candidate),
            (Self::Boolean(left), ScalarValue::Boolean(right)) => left == right,
            (
                Self::Never | Self::Number(_) | Self::Text(_) | Self::Boolean(_),
                ScalarValue::Blank
                | ScalarValue::Number(_)
                | ScalarValue::Text(_)
                | ScalarValue::Boolean(_)
                | ScalarValue::Error(_),
            ) => false,
        }
    }
}

pub(super) fn evaluate_exact_match<Reader: FormulaReferenceReader>(
    argument_count: usize,
    mut input: impl FnMut(FunctionInput, &mut Reader) -> Option<FunctionValue>,
    reader: &mut Reader,
) -> ScalarValue {
    if argument_count != 3 {
        return calculation_error();
    }
    let Some(lookup_value) = input(FunctionInput::Argument(0), reader) else {
        return calculation_error();
    };
    let lookup_value = scalarize(lookup_value, reader);
    if let ScalarValue::Error(error) = lookup_value {
        return ScalarValue::Error(error);
    }
    let Some(lookup_source) = input(FunctionInput::Argument(1), reader) else {
        return calculation_error();
    };
    let Some(match_type) = input(FunctionInput::Argument(2), reader) else {
        return calculation_error();
    };
    let match_type = scalarize(match_type, reader);
    let match_type = match numeric_operand(&match_type) {
        Ok(match_type) => match_type,
        Err(error) => return ScalarValue::Error(error),
    };
    if match_type != 0.0 {
        return ScalarValue::Error(SpreadsheetError::Value);
    }
    let mut matcher = ExactMatcher::new(&lookup_value);
    match lookup_source {
        FunctionValue::Cell(address) => match_cell(&mut matcher, address, reader),
        FunctionValue::Range(range) => match_range(&mut matcher, range, reader),
        FunctionValue::Scalar(ScalarValue::Error(error)) => ScalarValue::Error(error),
        FunctionValue::Scalar(
            ScalarValue::Blank
            | ScalarValue::Number(_)
            | ScalarValue::Text(_)
            | ScalarValue::Boolean(_),
        ) => ScalarValue::Error(SpreadsheetError::Value),
    }
}

fn match_cell(
    matcher: &mut ExactMatcher,
    address: CellAddress,
    reader: &mut impl FormulaReferenceReader,
) -> ScalarValue {
    let candidate = reader
        .read_cell(address)
        .unwrap_or(ScalarValue::Error(SpreadsheetError::Reference));
    if matcher.matches(&candidate) {
        position(1)
    } else {
        ScalarValue::Error(SpreadsheetError::NotAvailable)
    }
}

fn match_range(
    matcher: &mut ExactMatcher,
    range: CellRange,
    reader: &mut impl FormulaReferenceReader,
) -> ScalarValue {
    let height = range.end_exclusive().row() - range.start().row();
    let width = range.end_exclusive().column() - range.start().column();
    if height != 1 && width != 1 {
        return ScalarValue::Error(SpreadsheetError::Value);
    }
    let mut current = 0_u32;
    let mut match_position = None;
    reader.visit_range_positions(range, &mut |candidate| {
        let Some(next) = current.checked_add(1) else {
            return false;
        };
        current = next;
        if matcher.matches(candidate) {
            match_position = Some(current);
            false
        } else {
            true
        }
    });
    match_position.map_or(ScalarValue::Error(SpreadsheetError::NotAvailable), position)
}

fn position(position: u32) -> ScalarValue {
    SpreadsheetNumber::new(f64::from(position)).map_or(
        ScalarValue::Error(SpreadsheetError::Number),
        ScalarValue::Number,
    )
}

fn calculation_error() -> ScalarValue {
    ScalarValue::Error(SpreadsheetError::Calculation)
}
