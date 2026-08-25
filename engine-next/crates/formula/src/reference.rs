//! Explicit reference modes before and after workbook binding.

use msheet_next_semantics::{DefinedNameId, SheetId};

use crate::FormulaLookupName;

/// One explicitly absolute or relative reference axis.
#[derive(Clone, Copy, Debug, Eq, Hash, PartialEq)]
pub enum AxisReference {
    /// Zero-based absolute row or column index.
    Absolute(u32),
    /// Signed offset from the formula cell address.
    Relative(i32),
}

/// Sheet target accepted from a locale-neutral unbound formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum UnboundSheetReference {
    /// Contextual current-sheet semantics.
    Current,
    /// Explicit sheet lookup requiring workbook binding.
    Named(FormulaLookupName),
}

/// Durable canonical sheet target.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CanonicalSheetReference {
    /// Contextual current-sheet semantics; the formula address supplies the sheet.
    Current,
    /// Explicit stable target that survives presentation rename.
    Explicit(SheetId),
    /// Durable lookup intent for a currently missing explicit target.
    Unresolved(FormulaLookupName),
}

/// Unbound positional cell reference.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct UnboundCellReference {
    sheet: UnboundSheetReference,
    row: AxisReference,
    column: AxisReference,
}

impl UnboundCellReference {
    /// Constructs an unbound cell reference with explicit axis modes.
    #[must_use]
    pub const fn new(
        sheet: UnboundSheetReference,
        row: AxisReference,
        column: AxisReference,
    ) -> Self {
        Self { sheet, row, column }
    }

    /// Returns the unbound sheet target.
    #[must_use]
    pub const fn sheet(&self) -> &UnboundSheetReference {
        &self.sheet
    }

    /// Returns the row reference mode.
    #[must_use]
    pub const fn row(&self) -> AxisReference {
        self.row
    }

    /// Returns the column reference mode.
    #[must_use]
    pub const fn column(&self) -> AxisReference {
        self.column
    }
}

/// Canonical positional cell reference.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CanonicalCellReference {
    sheet: CanonicalSheetReference,
    row: AxisReference,
    column: AxisReference,
}

impl CanonicalCellReference {
    /// Constructs a canonical cell reference with explicit axis modes.
    #[must_use]
    pub const fn new(
        sheet: CanonicalSheetReference,
        row: AxisReference,
        column: AxisReference,
    ) -> Self {
        Self { sheet, row, column }
    }

    /// Returns the canonical sheet target.
    #[must_use]
    pub const fn sheet(&self) -> &CanonicalSheetReference {
        &self.sheet
    }

    /// Returns the row reference mode.
    #[must_use]
    pub const fn row(&self) -> AxisReference {
        self.row
    }

    /// Returns the column reference mode.
    #[must_use]
    pub const fn column(&self) -> AxisReference {
        self.column
    }
}

/// Name lookup accepted from an unbound formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum UnboundNameReference {
    /// Placement-contextual worksheet-first, then workbook lookup.
    Contextual(FormulaLookupName),
    /// Explicit workbook-scope lookup.
    WorkbookQualified(FormulaLookupName),
    /// Explicit lookup within a named worksheet.
    WorksheetQualified {
        /// Sheet lookup key.
        sheet: FormulaLookupName,
        /// Defined-name lookup key.
        name: FormulaLookupName,
    },
}

/// Declared scope of a durable unresolved name lookup.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CanonicalNameScope {
    /// Explicit workbook scope.
    Workbook,
    /// Explicit worksheet scope, which may itself remain unresolved.
    Worksheet(CanonicalSheetReference),
}

/// Durable canonical name reference.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CanonicalNameReference {
    /// Placement-contextual worksheet-first, then workbook lookup.
    Contextual(FormulaLookupName),
    /// Explicit stable defined-name target.
    Explicit(DefinedNameId),
    /// Durable lookup intent for a currently missing explicit target.
    Unresolved {
        /// Declared lookup scope.
        scope: CanonicalNameScope,
        /// Normalized lookup key.
        name: FormulaLookupName,
    },
}

/// Reference expression accepted from an unbound formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum UnboundReference {
    /// Positional cell reference.
    Cell(UnboundCellReference),
    /// Defined-name reference.
    Name(UnboundNameReference),
}

/// Durable canonical reference expression.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum CanonicalReference {
    /// Positional cell reference.
    Cell(CanonicalCellReference),
    /// Defined-name reference.
    Name(CanonicalNameReference),
}
