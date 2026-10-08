//! Bounded reference-form `INDEX` selection.

use msheet_next_semantics::{
    CellAddress, CellCoordinate, CellRange, ScalarValue, SpreadsheetError,
};

use super::math::truncated_integer;
use super::{FormulaReferenceReader, FunctionInput, FunctionValue, scalarize};

pub(super) fn evaluate_index<Reader: FormulaReferenceReader>(
    argument_count: usize,
    mut input: impl FnMut(FunctionInput, &mut Reader) -> Option<FunctionValue>,
    reader: &mut Reader,
) -> FunctionValue {
    let Some(source) = input(FunctionInput::Argument(0), reader) else {
        return calculation_error();
    };
    if let FunctionValue::Scalar(value) = &source {
        return match value {
            ScalarValue::Error(_) => FunctionValue::Scalar(value.clone()),
            ScalarValue::Blank
            | ScalarValue::Number(_)
            | ScalarValue::Text(_)
            | ScalarValue::Boolean(_) => value_error(),
        };
    }
    let Some(row) = read_index(input(FunctionInput::Argument(1), reader), reader) else {
        return calculation_error();
    };
    let column_value = (argument_count >= 3)
        .then(|| input(FunctionInput::Argument(2), reader))
        .flatten();
    let column = match column_value {
        Some(value) => match read_index(Some(value), reader) {
            Some(column) => Some(column),
            None => return calculation_error(),
        },
        None => None,
    };
    let (row, column) = normalize_selectors(&source, row, column);
    select_reference(&source, row, column)
}

fn read_index(
    value: Option<FunctionValue>,
    reader: &mut impl FormulaReferenceReader,
) -> Option<Result<u32, SpreadsheetError>> {
    let scalar = scalarize(value?, reader);
    Some(
        truncated_integer(&scalar)
            .and_then(|index| u32::try_from(index).map_err(|_| SpreadsheetError::Reference)),
    )
}

fn normalize_selectors(
    source: &FunctionValue,
    row: Result<u32, SpreadsheetError>,
    column: Option<Result<u32, SpreadsheetError>>,
) -> (Result<u32, SpreadsheetError>, Result<u32, SpreadsheetError>) {
    let Some(column) = column else {
        let (height, width) = dimensions(source);
        return if height == 1 {
            (Ok(1), row)
        } else if width == 1 {
            (row, Ok(1))
        } else {
            (row, Ok(0))
        };
    };
    (row, column)
}

fn dimensions(source: &FunctionValue) -> (u32, u32) {
    match source {
        FunctionValue::Cell(_) => (1, 1),
        FunctionValue::Range(range) => (
            range.end_exclusive().row() - range.start().row(),
            range.end_exclusive().column() - range.start().column(),
        ),
        FunctionValue::Scalar(_) => (0, 0),
    }
}

fn select_reference(
    source: &FunctionValue,
    row: Result<u32, SpreadsheetError>,
    column: Result<u32, SpreadsheetError>,
) -> FunctionValue {
    let row = match row {
        Ok(row) => row,
        Err(error) => return FunctionValue::Scalar(ScalarValue::Error(error)),
    };
    let column = match column {
        Ok(column) => column,
        Err(error) => return FunctionValue::Scalar(ScalarValue::Error(error)),
    };
    match source {
        FunctionValue::Cell(address) => select_cell(*address, row, column),
        FunctionValue::Range(range) => select_range(*range, row, column),
        FunctionValue::Scalar(_) => value_error(),
    }
}

fn select_cell(address: CellAddress, row: u32, column: u32) -> FunctionValue {
    if row <= 1 && column <= 1 {
        FunctionValue::Cell(address)
    } else {
        reference_error()
    }
}

fn select_range(range: CellRange, row: u32, column: u32) -> FunctionValue {
    let height = range.end_exclusive().row() - range.start().row();
    let width = range.end_exclusive().column() - range.start().column();
    if row > height || column > width {
        return reference_error();
    }
    match (row, column) {
        (0, 0) => FunctionValue::Range(range),
        (0, column) => column_slice(range, column),
        (row, 0) => row_slice(range, row),
        (row, column) => selected_cell(range, row, column),
    }
}

fn column_slice(range: CellRange, column: u32) -> FunctionValue {
    let Some(start_column) = range.start().column().checked_add(column - 1) else {
        return reference_error();
    };
    make_range(
        range,
        CellCoordinate::new(range.start().row(), start_column),
        CellCoordinate::new(range.end_exclusive().row(), start_column + 1),
    )
}

fn row_slice(range: CellRange, row: u32) -> FunctionValue {
    let Some(start_row) = range.start().row().checked_add(row - 1) else {
        return reference_error();
    };
    make_range(
        range,
        CellCoordinate::new(start_row, range.start().column()),
        CellCoordinate::new(start_row + 1, range.end_exclusive().column()),
    )
}

fn selected_cell(range: CellRange, row: u32, column: u32) -> FunctionValue {
    let Some(selected_row) = range.start().row().checked_add(row - 1) else {
        return reference_error();
    };
    let Some(selected_column) = range.start().column().checked_add(column - 1) else {
        return reference_error();
    };
    FunctionValue::Cell(CellAddress::new(
        range.sheet_id(),
        CellCoordinate::new(selected_row, selected_column),
    ))
}

fn make_range(range: CellRange, start: CellCoordinate, end: CellCoordinate) -> FunctionValue {
    CellRange::new(range.sheet_id(), start, end)
        .map_or_else(|_| reference_error(), FunctionValue::Range)
}

fn calculation_error() -> FunctionValue {
    FunctionValue::Scalar(ScalarValue::Error(SpreadsheetError::Calculation))
}

fn reference_error() -> FunctionValue {
    FunctionValue::Scalar(ScalarValue::Error(SpreadsheetError::Reference))
}

fn value_error() -> FunctionValue {
    FunctionValue::Scalar(ScalarValue::Error(SpreadsheetError::Value))
}
