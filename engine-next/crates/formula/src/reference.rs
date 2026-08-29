//! Explicit reference modes before and after formula entry.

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

/// Sheet target produced by locale-neutral parsing.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ParsedSheetReference {
    /// Contextual current-sheet semantics.
    Current,
    /// Explicit sheet lookup resolved when the formula enters a workbook.
    Named(FormulaLookupName),
}

/// Durable sheet target stored in a workbook formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaSheetReference {
    /// Contextual current-sheet semantics; the formula address supplies the sheet.
    Current,
    /// Explicit stable target that survives presentation rename.
    Sheet(SheetId),
    /// Explicit sheet lookup that failed when the formula entered the workbook.
    Broken,
}

/// Parsed positional cell reference.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParsedCellReference {
    sheet: ParsedSheetReference,
    row: AxisReference,
    column: AxisReference,
}

impl ParsedCellReference {
    /// Constructs a parsed cell reference with explicit axis modes.
    #[must_use]
    pub const fn new(
        sheet: ParsedSheetReference,
        row: AxisReference,
        column: AxisReference,
    ) -> Self {
        Self { sheet, row, column }
    }

    /// Returns the parsed sheet target.
    #[must_use]
    pub const fn sheet(&self) -> &ParsedSheetReference {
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

/// Durable positional cell reference.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FormulaCellReference {
    sheet: FormulaSheetReference,
    row: AxisReference,
    column: AxisReference,
}

impl FormulaCellReference {
    /// Constructs a durable cell reference with explicit axis modes.
    #[must_use]
    pub const fn new(
        sheet: FormulaSheetReference,
        row: AxisReference,
        column: AxisReference,
    ) -> Self {
        Self { sheet, row, column }
    }

    /// Returns the durable sheet target.
    #[must_use]
    pub const fn sheet(&self) -> &FormulaSheetReference {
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

/// Name lookup accepted from a parsed formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ParsedNameReference {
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
pub enum FormulaNameScope {
    /// Explicit workbook scope.
    Workbook,
    /// Explicit worksheet scope, which may itself remain unresolved.
    Worksheet(FormulaSheetReference),
}

/// Durable formula name reference.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaNameReference {
    /// Placement-contextual worksheet-first, then workbook lookup.
    Contextual(FormulaLookupName),
    /// Explicit stable defined-name target.
    Explicit(DefinedNameId),
    /// Durable lookup intent for a currently missing explicit target.
    Unresolved {
        /// Declared lookup scope.
        scope: FormulaNameScope,
        /// Normalized lookup key.
        name: FormulaLookupName,
    },
}

/// Reference expression accepted from a parsed formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ParsedReference {
    /// Positional cell reference.
    Cell(ParsedCellReference),
    /// Defined-name reference.
    Name(ParsedNameReference),
}

/// Durable workbook formula reference expression.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaReference {
    /// Positional cell reference.
    Cell(FormulaCellReference),
    /// Cell reference whose relative coordinate was already invalid when a
    /// structural edit relocated its containing formula.
    InvalidCell,
    /// Cell reference permanently invalidated by structural deletion.
    DeletedCell,
    /// Defined-name reference.
    Name(FormulaNameReference),
}
