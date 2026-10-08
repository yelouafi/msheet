//! Spreadsheet scalar and array value algebra.

use std::fmt;

/// A finite spreadsheet number.
#[derive(Clone, Copy, Debug, PartialEq, PartialOrd)]
pub struct SpreadsheetNumber(f64);

impl SpreadsheetNumber {
    /// Returns a number when the input is finite.
    #[must_use]
    pub fn new(value: f64) -> Option<Self> {
        value.is_finite().then_some(Self(value))
    }

    /// Returns the finite host representation.
    #[must_use]
    pub const fn get(self) -> f64 {
        self.0
    }
}

/// User-observable spreadsheet error values.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum SpreadsheetError {
    /// `#NULL!` intersection error.
    Null,
    /// `#DIV/0!` division-by-zero error.
    DivisionByZero,
    /// `#VALUE!` type or coercion error.
    Value,
    /// `#REF!` invalid-reference error.
    Reference,
    /// `#NAME?` unknown-name error.
    Name,
    /// `#NUM!` invalid numeric result.
    Number,
    /// `#N/A` unavailable-value error.
    NotAvailable,
    /// `#SPILL!` blocked dynamic-array result.
    Spill,
    /// `#CALC!` defined calculation error.
    Calculation,
    /// Circular-reference error under the initial non-iterative contract.
    CircularReference,
}

/// Published scalar spreadsheet values.
#[derive(Clone, Debug, PartialEq)]
pub enum ScalarValue {
    /// A true blank scalar.
    Blank,
    /// A finite numeric scalar.
    Number(SpreadsheetNumber),
    /// A text scalar; empty text remains distinct from blank.
    Text(String),
    /// A Boolean scalar.
    Boolean(bool),
    /// A spreadsheet error value.
    Error(SpreadsheetError),
}

/// Published calculated output owned by one canonical result address.
///
/// Scalar values occupy only their address. Array values remain attached to
/// their formula anchor; the workbook calculation snapshot derives their
/// visible scalar cells and spill footprint.
#[derive(Clone, Debug, PartialEq)]
pub enum CalculatedValue {
    /// One scalar calculated result.
    Scalar(ScalarValue),
    /// One non-empty rectangular result awaiting spill projection.
    Array(ArrayValue),
}

impl From<ScalarValue> for CalculatedValue {
    fn from(value: ScalarValue) -> Self {
        Self::Scalar(value)
    }
}

/// Failure to construct a rectangular array value.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum ArrayValueError {
    /// At least one array dimension is zero.
    ZeroDimension,
    /// The dimensions overflow the platform's addressable element count.
    DimensionOverflow,
    /// The element count does not equal rows multiplied by columns.
    ElementCountMismatch,
}

impl fmt::Display for ArrayValueError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::ZeroDimension => formatter.write_str("array dimensions must be non-zero"),
            Self::DimensionOverflow => formatter.write_str("array dimensions overflow"),
            Self::ElementCountMismatch => {
                formatter.write_str("array element count does not match its dimensions")
            }
        }
    }
}

impl std::error::Error for ArrayValueError {}

/// Immutable, non-empty rectangular calculated array.
#[derive(Clone, Debug, PartialEq)]
pub struct ArrayValue {
    rows: usize,
    columns: usize,
    elements: Vec<ScalarValue>,
}

impl ArrayValue {
    /// Constructs an array in row-major order.
    ///
    /// # Errors
    ///
    /// Returns [`ArrayValueError`] for a zero dimension, dimension overflow, or
    /// an element count that does not match the rectangular shape.
    pub fn new(
        rows: usize,
        columns: usize,
        elements: Vec<ScalarValue>,
    ) -> Result<Self, ArrayValueError> {
        if rows == 0 || columns == 0 {
            return Err(ArrayValueError::ZeroDimension);
        }
        let expected = rows
            .checked_mul(columns)
            .ok_or(ArrayValueError::DimensionOverflow)?;
        if expected != elements.len() {
            return Err(ArrayValueError::ElementCountMismatch);
        }
        Ok(Self {
            rows,
            columns,
            elements,
        })
    }

    /// Returns the row count.
    #[must_use]
    pub const fn rows(&self) -> usize {
        self.rows
    }

    /// Returns the column count.
    #[must_use]
    pub const fn columns(&self) -> usize {
        self.columns
    }

    /// Returns the row-major immutable elements.
    #[must_use]
    pub fn elements(&self) -> &[ScalarValue] {
        &self.elements
    }
}

#[cfg(test)]
mod tests {
    use super::{ArrayValue, ArrayValueError, CalculatedValue, ScalarValue, SpreadsheetNumber};

    #[test]
    fn only_finite_numbers_can_be_published() {
        assert!(SpreadsheetNumber::new(f64::NAN).is_none());
        assert!(SpreadsheetNumber::new(f64::INFINITY).is_none());
        assert!(SpreadsheetNumber::new(f64::NEG_INFINITY).is_none());
        assert_eq!(
            SpreadsheetNumber::new(2.5).map(SpreadsheetNumber::get),
            Some(2.5)
        );
    }

    #[test]
    fn blank_and_empty_text_are_distinct() {
        assert_ne!(ScalarValue::Blank, ScalarValue::Text(String::new()));
    }

    #[test]
    fn array_shape_is_validated() {
        assert_eq!(
            ArrayValue::new(1, 2, vec![ScalarValue::Blank]),
            Err(ArrayValueError::ElementCountMismatch)
        );
        assert_eq!(
            ArrayValue::new(0, 1, Vec::new()),
            Err(ArrayValueError::ZeroDimension)
        );
    }

    #[test]
    fn scalar_results_convert_without_losing_value_distinctions() {
        let empty_text = ScalarValue::Text(String::new());

        assert_eq!(
            CalculatedValue::from(empty_text.clone()),
            CalculatedValue::Scalar(empty_text)
        );
    }
}
