//! Canonical worksheet identity and naming values.

use std::fmt;

use msheet_next_formula::FormulaLookupName;
use msheet_next_semantics::SheetId;

/// Failure to construct a canonical worksheet name.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum SheetNameError {
    /// Display text is empty or whitespace.
    EmptyDisplayName,
    /// The supplied normalized form is empty or whitespace.
    EmptyLookupKey,
}

impl fmt::Display for SheetNameError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid worksheet name: {self:?}")
    }
}

impl std::error::Error for SheetNameError {}

/// Worksheet display text paired with its explicit normalized lookup key.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct SheetName {
    display: String,
    lookup_key: FormulaLookupName,
}

impl SheetName {
    /// Constructs a name from display text and a boundary-normalized key.
    ///
    /// # Errors
    ///
    /// Returns [`SheetNameError::EmptyDisplayName`] for empty display text.
    pub fn new(
        display: impl Into<String>,
        lookup_key: FormulaLookupName,
    ) -> Result<Self, SheetNameError> {
        let display = display.into();
        if display.trim().is_empty() {
            return Err(SheetNameError::EmptyDisplayName);
        }
        Ok(Self {
            display,
            lookup_key,
        })
    }

    /// Constructs a name whose display text is already its normalized key.
    ///
    /// # Errors
    ///
    /// Returns [`SheetNameError`] when the value is empty or whitespace.
    pub fn from_normalized(normalized: impl Into<String>) -> Result<Self, SheetNameError> {
        let normalized = normalized.into();
        let lookup_key = FormulaLookupName::from_normalized(normalized.clone())
            .map_err(|_| SheetNameError::EmptyLookupKey)?;
        Self::new(normalized, lookup_key)
    }

    /// Returns the authored worksheet display text.
    #[must_use]
    pub fn display(&self) -> &str {
        &self.display
    }

    /// Returns the explicit normalized lookup key.
    #[must_use]
    pub const fn lookup_key(&self) -> &FormulaLookupName {
        &self.lookup_key
    }
}

/// One canonical worksheet in workbook order.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct Worksheet {
    id: SheetId,
    name: SheetName,
}

impl Worksheet {
    /// Constructs a worksheet with stable identity and canonical name.
    #[must_use]
    pub const fn new(id: SheetId, name: SheetName) -> Self {
        Self { id, name }
    }

    /// Returns the stable worksheet identity.
    #[must_use]
    pub const fn id(&self) -> SheetId {
        self.id
    }

    /// Returns the canonical worksheet name.
    #[must_use]
    pub const fn name(&self) -> &SheetName {
        &self.name
    }

    pub(crate) fn rename(&mut self, name: SheetName) {
        self.name = name;
    }
}
