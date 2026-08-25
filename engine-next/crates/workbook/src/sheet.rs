//! Canonical worksheet identity, naming, and sparse cell storage.

use std::collections::BTreeMap;
use std::fmt;
use std::sync::Arc;

use msheet_next_formula::{FormulaLookupName, FormulaPresentation};
use msheet_next_semantics::{CellCoordinate, ScalarValue, SheetId};

use crate::CellContent;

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

#[derive(Clone, Debug, PartialEq)]
struct WorksheetData {
    id: SheetId,
    name: SheetName,
    cells: BTreeMap<CellCoordinate, CellContent>,
}

/// One canonical worksheet in workbook order.
///
/// Clones share immutable worksheet storage. The first edit to a cloned
/// worksheet makes only that worksheet private, leaving unaffected worksheets
/// shared between workbook versions.
#[derive(Clone, Debug, PartialEq)]
pub struct Worksheet {
    data: Arc<WorksheetData>,
}

impl Worksheet {
    /// Constructs an empty worksheet with stable identity and canonical name.
    #[must_use]
    pub fn new(id: SheetId, name: SheetName) -> Self {
        Self {
            data: Arc::new(WorksheetData {
                id,
                name,
                cells: BTreeMap::new(),
            }),
        }
    }

    /// Returns the stable worksheet identity.
    #[must_use]
    pub fn id(&self) -> SheetId {
        self.data.id
    }

    /// Returns the canonical worksheet name.
    #[must_use]
    pub fn name(&self) -> &SheetName {
        &self.data.name
    }

    /// Returns canonical content at a coordinate, or `None` when no authored
    /// content entry exists.
    #[must_use]
    pub fn cell(&self, coordinate: CellCoordinate) -> Option<&CellContent> {
        self.data.cells.get(&coordinate)
    }

    pub(crate) fn rename(&mut self, name: SheetName) {
        Arc::make_mut(&mut self.data).name = name;
    }

    pub(crate) fn set_literal(&mut self, coordinate: CellCoordinate, value: ScalarValue) {
        self.set_content(coordinate, CellContent::Literal(value));
    }

    pub(crate) fn set_content(&mut self, coordinate: CellCoordinate, content: CellContent) {
        Arc::make_mut(&mut self.data)
            .cells
            .insert(coordinate, content);
    }

    pub(crate) fn clear_cell(&mut self, coordinate: CellCoordinate) {
        Arc::make_mut(&mut self.data).cells.remove(&coordinate);
    }

    pub(crate) fn replace_formula_presentation(
        &mut self,
        coordinate: CellCoordinate,
        presentation: FormulaPresentation,
    ) -> bool {
        Arc::make_mut(&mut self.data)
            .cells
            .get_mut(&coordinate)
            .is_some_and(|content| content.replace_formula_presentation(presentation))
    }

    pub(crate) fn cells(&self) -> &BTreeMap<CellCoordinate, CellContent> {
        &self.data.cells
    }

    #[cfg(test)]
    pub(crate) fn shares_storage_with(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.data, &other.data)
    }
}
