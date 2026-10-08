//! Formula versions, identities, and operators.

use std::fmt;
use std::num::NonZeroU32;

/// Version of the durable stored formula schema.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum FormulaIrVersion {
    /// Initial stored formula representation.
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
    /// Stable semantic identity of the phase-one `RAND` function.
    pub const RAND: Self = Self(NonZeroU32::MIN);

    /// Stable semantic identity of `ABS`.
    pub const ABS: Self = Self(NonZeroU32::MIN.saturating_add(1));

    /// Stable semantic identity of `SIGN`.
    pub const SIGN: Self = Self(NonZeroU32::MIN.saturating_add(2));

    /// Stable semantic identity of `SQRT`.
    pub const SQRT: Self = Self(NonZeroU32::MIN.saturating_add(3));

    /// Stable semantic identity of `ROUND`.
    pub const ROUND: Self = Self(NonZeroU32::MIN.saturating_add(4));

    /// Stable semantic identity of `INT`.
    pub const INT: Self = Self(NonZeroU32::MIN.saturating_add(5));

    /// Stable semantic identity of `TRUNC`.
    pub const TRUNC: Self = Self(NonZeroU32::MIN.saturating_add(6));

    /// Stable semantic identity of `MOD`.
    pub const MOD: Self = Self(NonZeroU32::MIN.saturating_add(7));

    /// Stable semantic identity of `POWER`.
    pub const POWER: Self = Self(NonZeroU32::MIN.saturating_add(8));

    /// Stable semantic identity of `PI`.
    pub const PI: Self = Self(NonZeroU32::MIN.saturating_add(9));

    /// Stable semantic identity of `EXP`.
    pub const EXP: Self = Self(NonZeroU32::MIN.saturating_add(10));

    /// Stable semantic identity of `LN`.
    pub const LN: Self = Self(NonZeroU32::MIN.saturating_add(11));

    /// Stable semantic identity of `LOG10`.
    pub const LOG10: Self = Self(NonZeroU32::MIN.saturating_add(12));

    /// Stable semantic identity of `LOG`.
    pub const LOG: Self = Self(NonZeroU32::MIN.saturating_add(13));

    /// Stable semantic identity of `SUM`.
    pub const SUM: Self = Self(NonZeroU32::MIN.saturating_add(14));

    /// Stable semantic identity of `COUNT`.
    pub const COUNT: Self = Self(NonZeroU32::MIN.saturating_add(15));

    /// Stable semantic identity of `COUNTA`.
    pub const COUNTA: Self = Self(NonZeroU32::MIN.saturating_add(16));

    /// Stable semantic identity of `MIN`.
    pub const MIN: Self = Self(NonZeroU32::MIN.saturating_add(17));

    /// Stable semantic identity of `MAX`.
    pub const MAX: Self = Self(NonZeroU32::MIN.saturating_add(18));

    /// Stable semantic identity of `AVERAGE`.
    pub const AVERAGE: Self = Self(NonZeroU32::MIN.saturating_add(19));

    /// Stable semantic identity of reference-form `INDEX`.
    pub const INDEX: Self = Self(NonZeroU32::MIN.saturating_add(20));

    /// Stable semantic identity of `MATCH`.
    pub const MATCH: Self = Self(NonZeroU32::MIN.saturating_add(21));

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
