//! Canonical defined-name identity, scope, spelling, and direct-cell target.

use std::fmt;

use msheet_next_formula::FormulaLookupName;
use msheet_next_semantics::{CellAddress, DefinedNameId, SheetId};

use crate::{CanonicalWorkbook, CommandResult, PrepareError};

/// Failure to construct a canonical defined-name spelling.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum DefinedNameNameError {
    /// Display text is empty or whitespace.
    EmptyDisplayName,
    /// The supplied normalized form is empty or whitespace.
    EmptyLookupKey,
}

impl fmt::Display for DefinedNameNameError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "invalid defined name: {self:?}")
    }
}

impl std::error::Error for DefinedNameNameError {}

/// Defined-name display text paired with its boundary-normalized lookup key.
#[derive(Clone, Debug, Eq, Hash, PartialEq)]
pub struct DefinedNameName {
    display: String,
    lookup_key: FormulaLookupName,
}

impl DefinedNameName {
    /// Constructs a name from display text and a boundary-normalized key.
    ///
    /// # Errors
    ///
    /// Returns [`DefinedNameNameError::EmptyDisplayName`] for empty display
    /// text.
    pub fn new(
        display: impl Into<String>,
        lookup_key: FormulaLookupName,
    ) -> Result<Self, DefinedNameNameError> {
        let display = display.into();
        if display.trim().is_empty() {
            return Err(DefinedNameNameError::EmptyDisplayName);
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
    /// Returns [`DefinedNameNameError`] when the value is empty or whitespace.
    pub fn from_normalized(normalized: impl Into<String>) -> Result<Self, DefinedNameNameError> {
        let normalized = normalized.into();
        let lookup_key = FormulaLookupName::from_normalized(normalized.clone())
            .map_err(|_| DefinedNameNameError::EmptyLookupKey)?;
        Self::new(normalized, lookup_key)
    }

    /// Returns the authored display text.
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

/// Lookup scope owned by one defined-name definition.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum DefinedNameScope {
    /// Name visible throughout the workbook unless shadowed contextually.
    Workbook,
    /// Name visible contextually only to formulas on this worksheet.
    Worksheet(SheetId),
}

/// Canonical target of one direct-cell defined name.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum DefinedNameTarget {
    /// Current positional cell target.
    Cell(CellAddress),
    /// Target permanently invalidated by structural deletion.
    DeletedCell,
}

impl DefinedNameTarget {
    /// Returns the current cell address, or `None` for a deleted target.
    #[must_use]
    pub const fn cell_address(self) -> Option<CellAddress> {
        match self {
            Self::Cell(address) => Some(address),
            Self::DeletedCell => None,
        }
    }
}

/// One stable canonical definition targeting a direct cell.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct DefinedName {
    id: DefinedNameId,
    name: DefinedNameName,
    scope: DefinedNameScope,
    target: DefinedNameTarget,
}

impl DefinedName {
    /// Constructs one canonical direct-cell definition.
    #[must_use]
    pub const fn new(
        id: DefinedNameId,
        name: DefinedNameName,
        scope: DefinedNameScope,
        target: CellAddress,
    ) -> Self {
        Self {
            id,
            name,
            scope,
            target: DefinedNameTarget::Cell(target),
        }
    }

    /// Constructs one canonical definition from an existing target state.
    #[must_use]
    pub const fn from_target(
        id: DefinedNameId,
        name: DefinedNameName,
        scope: DefinedNameScope,
        target: DefinedNameTarget,
    ) -> Self {
        Self {
            id,
            name,
            scope,
            target,
        }
    }

    /// Returns the stable identity of this exact definition.
    #[must_use]
    pub const fn id(&self) -> DefinedNameId {
        self.id
    }

    /// Returns the canonical spelling.
    #[must_use]
    pub const fn name(&self) -> &DefinedNameName {
        &self.name
    }

    /// Returns the definition's lookup scope.
    #[must_use]
    pub const fn scope(&self) -> DefinedNameScope {
        self.scope
    }

    /// Returns the direct-cell target state.
    #[must_use]
    pub const fn target(&self) -> DefinedNameTarget {
        self.target
    }

    pub(crate) fn rename(&mut self, name: DefinedNameName) {
        self.name = name;
    }

    pub(crate) const fn retarget(&mut self, target: DefinedNameTarget) {
        self.target = target;
    }
}

pub(crate) struct DefinedNameIdAllocator {
    next_token: Option<u128>,
}

impl DefinedNameIdAllocator {
    pub(crate) const fn new(next_token: Option<u128>) -> Self {
        Self { next_token }
    }

    pub(crate) fn allocate(&mut self) -> Result<DefinedNameId, PrepareError> {
        let token = self
            .next_token
            .ok_or(PrepareError::DefinedNameIdentityExhausted)?;
        let name_id =
            DefinedNameId::new(token).map_err(|_| PrepareError::DefinedNameIdentityExhausted)?;
        self.next_token = token.checked_add(1);
        Ok(name_id)
    }

    pub(crate) const fn next_token(&self) -> Option<u128> {
        self.next_token
    }
}

pub(crate) fn define_name(
    canonical: &mut CanonicalWorkbook,
    name: DefinedNameName,
    scope: DefinedNameScope,
    target: CellAddress,
    name_ids: &mut DefinedNameIdAllocator,
) -> Result<CommandResult, PrepareError> {
    ensure_scope_exists(canonical, scope)?;
    ensure_sheet_exists(canonical, target.sheet_id())?;
    ensure_unique_name(canonical, &name, scope, None)?;
    let name_id = name_ids.allocate()?;
    canonical.push_defined_name(DefinedName::new(name_id, name, scope, target));
    Ok(CommandResult::NameDefined { name_id })
}

pub(crate) fn rename_defined_name(
    canonical: &mut CanonicalWorkbook,
    name_id: DefinedNameId,
    name: DefinedNameName,
) -> Result<CommandResult, PrepareError> {
    let scope = canonical
        .defined_name(name_id)
        .ok_or(PrepareError::UnknownDefinedName(name_id))?
        .scope();
    ensure_unique_name(canonical, &name, scope, Some(name_id))?;
    canonical
        .defined_name_mut(name_id)
        .ok_or(PrepareError::UnknownDefinedName(name_id))?
        .rename(name);
    Ok(CommandResult::DefinedNameRenamed { name_id })
}

pub(crate) fn delete_defined_name(
    canonical: &mut CanonicalWorkbook,
    name_id: DefinedNameId,
) -> Result<CommandResult, PrepareError> {
    canonical
        .remove_defined_name(name_id)
        .ok_or(PrepareError::UnknownDefinedName(name_id))?;
    Ok(CommandResult::DefinedNameDeleted { name_id })
}

fn ensure_scope_exists(
    canonical: &CanonicalWorkbook,
    scope: DefinedNameScope,
) -> Result<(), PrepareError> {
    match scope {
        DefinedNameScope::Workbook => Ok(()),
        DefinedNameScope::Worksheet(sheet_id) => ensure_sheet_exists(canonical, sheet_id),
    }
}

fn ensure_unique_name(
    canonical: &CanonicalWorkbook,
    name: &DefinedNameName,
    scope: DefinedNameScope,
    excluded_name: Option<DefinedNameId>,
) -> Result<(), PrepareError> {
    let duplicate = canonical.defined_names().iter().any(|definition| {
        Some(definition.id()) != excluded_name
            && definition.scope() == scope
            && definition.name().lookup_key() == name.lookup_key()
    });
    if duplicate {
        Err(PrepareError::DuplicateDefinedName {
            scope,
            name: name.clone(),
        })
    } else {
        Ok(())
    }
}

fn ensure_sheet_exists(
    canonical: &CanonicalWorkbook,
    sheet_id: SheetId,
) -> Result<(), PrepareError> {
    canonical
        .sheet(sheet_id)
        .map(|_| ())
        .ok_or(PrepareError::UnknownSheet(sheet_id))
}
