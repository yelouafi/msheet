//! Formula versions, identities, placement, and operators.

use std::fmt;
use std::num::NonZeroU32;

use msheet_next_semantics::{CellCoordinate, SheetId};

/// Version of the durable canonical formula schema.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum FormulaIrVersion {
    /// Initial canonical formula representation.
    V1,
}

/// Formula-local identity of one occurrence inside a validated AST.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct FormulaNodeId(usize);

impl FormulaNodeId {
    /// Constructs a node index.
    #[must_use]
    pub const fn new(index: usize) -> Self {
        Self(index)
    }

    /// Returns the node index.
    #[must_use]
    pub const fn index(self) -> usize {
        self.0
    }
}

/// Failure to construct a formula function identity.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct FormulaFunctionIdError;

impl fmt::Display for FormulaFunctionIdError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a formula function identity must be non-zero")
    }
}

impl std::error::Error for FormulaFunctionIdError {}

/// Stable semantic identity of a formula function.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct FormulaFunctionId(NonZeroU32);

impl FormulaFunctionId {
    /// Constructs a function identity from a registry-owned token.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaFunctionIdError`] when `token` is zero.
    pub fn new(token: u32) -> Result<Self, FormulaFunctionIdError> {
        NonZeroU32::new(token)
            .map(Self)
            .ok_or(FormulaFunctionIdError)
    }

    /// Returns the registry-owned token.
    #[must_use]
    pub const fn token(self) -> u32 {
        self.0.get()
    }
}

/// Failure to construct a normalized formula lookup key.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct FormulaLookupNameError;

impl fmt::Display for FormulaLookupNameError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("a formula lookup key must not be empty")
    }
}

impl std::error::Error for FormulaLookupNameError {}

/// Locale-neutral lookup key supplied by an authoring or import boundary.
///
/// The constructor requires callers to make normalization explicit but does not
/// choose the eventual case-folding or Unicode policy.
#[derive(Clone, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct FormulaLookupName(String);

impl FormulaLookupName {
    /// Constructs a non-empty key already normalized by its owning boundary.
    ///
    /// # Errors
    ///
    /// Returns [`FormulaLookupNameError`] when `normalized` is empty or
    /// whitespace.
    pub fn from_normalized(normalized: impl Into<String>) -> Result<Self, FormulaLookupNameError> {
        let normalized = normalized.into();
        if normalized.trim().is_empty() {
            return Err(FormulaLookupNameError);
        }
        Ok(Self(normalized))
    }

    /// Returns the normalized lookup key.
    #[must_use]
    pub fn as_str(&self) -> &str {
        &self.0
    }
}

/// Concrete anchor at which one formula is bound or prepared.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub struct FormulaPlacement {
    sheet_id: SheetId,
    coordinate: CellCoordinate,
}

impl FormulaPlacement {
    /// Constructs a formula placement.
    #[must_use]
    pub const fn new(sheet_id: SheetId, coordinate: CellCoordinate) -> Self {
        Self {
            sheet_id,
            coordinate,
        }
    }

    /// Returns the anchor sheet identity.
    #[must_use]
    pub const fn sheet_id(self) -> SheetId {
        self.sheet_id
    }

    /// Returns the anchor cell coordinate.
    #[must_use]
    pub const fn coordinate(self) -> CellCoordinate {
        self.coordinate
    }
}

/// Canonical unary operator identity.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum UnaryOperator {
    /// Numeric unary plus.
    Positive,
    /// Numeric negation.
    Negate,
    /// Percentage conversion.
    Percent,
}

/// Canonical binary operator identity.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum BinaryOperator {
    /// Numeric addition.
    Add,
    /// Numeric subtraction.
    Subtract,
    /// Numeric multiplication.
    Multiply,
    /// Numeric division.
    Divide,
    /// Numeric exponentiation.
    Power,
    /// Text concatenation.
    Concatenate,
    /// Equality comparison.
    Equal,
    /// Inequality comparison.
    NotEqual,
    /// Less-than comparison.
    LessThan,
    /// Less-than-or-equal comparison.
    LessThanOrEqual,
    /// Greater-than comparison.
    GreaterThan,
    /// Greater-than-or-equal comparison.
    GreaterThanOrEqual,
}
