//! Explicit reference modes before and after formula entry.

use msheet_next_semantics::{DefinedNameId, SheetId, TableColumnId, TableId};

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

/// Parsed bounded rectangular reference with one shared sheet target.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParsedRangeReference {
    sheet: ParsedSheetReference,
    first_row: AxisReference,
    first_column: AxisReference,
    second_row: AxisReference,
    second_column: AxisReference,
}

impl ParsedRangeReference {
    /// Constructs a parsed range from two inclusive endpoint encodings.
    #[must_use]
    pub const fn new(
        sheet: ParsedSheetReference,
        first_row: AxisReference,
        first_column: AxisReference,
        second_row: AxisReference,
        second_column: AxisReference,
    ) -> Self {
        Self {
            sheet,
            first_row,
            first_column,
            second_row,
            second_column,
        }
    }

    /// Returns the parsed sheet target shared by both endpoints.
    #[must_use]
    pub const fn sheet(&self) -> &ParsedSheetReference {
        &self.sheet
    }

    /// Returns the first endpoint row encoding.
    #[must_use]
    pub const fn first_row(&self) -> AxisReference {
        self.first_row
    }

    /// Returns the first endpoint column encoding.
    #[must_use]
    pub const fn first_column(&self) -> AxisReference {
        self.first_column
    }

    /// Returns the second endpoint row encoding.
    #[must_use]
    pub const fn second_row(&self) -> AxisReference {
        self.second_row
    }

    /// Returns the second endpoint column encoding.
    #[must_use]
    pub const fn second_column(&self) -> AxisReference {
        self.second_column
    }
}

/// Durable bounded rectangular reference with inclusive endpoint encodings.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct FormulaRangeReference {
    sheet: FormulaSheetReference,
    first_row: AxisReference,
    first_column: AxisReference,
    second_row: AxisReference,
    second_column: AxisReference,
}

impl FormulaRangeReference {
    /// Constructs a durable range whose endpoints share one sheet target.
    #[must_use]
    pub const fn new(
        sheet: FormulaSheetReference,
        first_row: AxisReference,
        first_column: AxisReference,
        second_row: AxisReference,
        second_column: AxisReference,
    ) -> Self {
        Self {
            sheet,
            first_row,
            first_column,
            second_row,
            second_column,
        }
    }

    /// Returns the durable sheet target shared by both endpoints.
    #[must_use]
    pub const fn sheet(&self) -> &FormulaSheetReference {
        &self.sheet
    }

    /// Returns the first endpoint row encoding.
    #[must_use]
    pub const fn first_row(&self) -> AxisReference {
        self.first_row
    }

    /// Returns the first endpoint column encoding.
    #[must_use]
    pub const fn first_column(&self) -> AxisReference {
        self.first_column
    }

    /// Returns the second endpoint row encoding.
    #[must_use]
    pub const fn second_row(&self) -> AxisReference {
        self.second_row
    }

    /// Returns the second endpoint column encoding.
    #[must_use]
    pub const fn second_column(&self) -> AxisReference {
        self.second_column
    }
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

/// Supported meaning of one structured table reference.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum StructuredReferenceKind {
    /// Complete header-excluding table column.
    Column,
    /// The referenced column at the containing formula's data-body row.
    CurrentRow,
}

/// Structured reference accepted from locale-neutral parsed input.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParsedStructuredReference {
    table: Option<FormulaLookupName>,
    column: FormulaLookupName,
    kind: StructuredReferenceKind,
}

impl ParsedStructuredReference {
    /// Constructs an explicit complete table-column reference.
    #[must_use]
    pub const fn column(table: FormulaLookupName, column: FormulaLookupName) -> Self {
        Self {
            table: Some(table),
            column,
            kind: StructuredReferenceKind::Column,
        }
    }

    /// Constructs a current-row reference resolved from formula placement.
    #[must_use]
    pub const fn current_row(column: FormulaLookupName) -> Self {
        Self {
            table: None,
            column,
            kind: StructuredReferenceKind::CurrentRow,
        }
    }

    /// Returns the explicit table lookup, absent for current-row syntax.
    #[must_use]
    pub const fn table(&self) -> Option<&FormulaLookupName> {
        self.table.as_ref()
    }

    /// Returns the normalized column lookup.
    #[must_use]
    pub const fn column_name(&self) -> &FormulaLookupName {
        &self.column
    }

    /// Returns the supported structured-reference selector.
    #[must_use]
    pub const fn kind(&self) -> StructuredReferenceKind {
        self.kind
    }
}

/// Durable structured reference bound to stable identities or unresolved intent.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaStructuredReference {
    /// Stable table and column identities resolved when the formula entered.
    Bound {
        /// Stable table identity.
        table_id: TableId,
        /// Stable table-column identity.
        column_id: TableColumnId,
        /// Complete-column or current-row meaning.
        kind: StructuredReferenceKind,
    },
    /// Lookup intent that did not resolve when the formula entered.
    Unresolved {
        /// Explicit table lookup, absent for contextual current-row syntax.
        table: Option<FormulaLookupName>,
        /// Normalized column lookup.
        column: FormulaLookupName,
        /// Complete-column or current-row meaning.
        kind: StructuredReferenceKind,
    },
}

/// Reference expression accepted from a parsed formula.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum ParsedReference {
    /// Positional cell reference.
    Cell(ParsedCellReference),
    /// Bounded rectangular reference.
    Range(ParsedRangeReference),
    /// Defined-name reference.
    Name(ParsedNameReference),
    /// Table-column or current-row structured reference.
    Structured(ParsedStructuredReference),
}

/// Durable workbook formula reference expression.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum FormulaReference {
    /// Positional cell reference.
    Cell(FormulaCellReference),
    /// Bounded rectangular reference.
    Range(FormulaRangeReference),
    /// Cell reference whose relative coordinate was already invalid when a
    /// structural edit relocated its containing formula.
    InvalidCell,
    /// Cell reference permanently invalidated by structural deletion.
    DeletedCell,
    /// Range whose endpoint encoding became permanently invalid after relocation.
    InvalidRange,
    /// Range completely removed or overwritten by a structural command.
    DeletedRange,
    /// Defined-name reference.
    Name(FormulaNameReference),
    /// Stable or durably unresolved structured table reference.
    Structured(FormulaStructuredReference),
}
