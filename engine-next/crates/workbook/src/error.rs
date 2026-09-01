//! Typed failures at engine construction, preparation, and publication.

use std::fmt;

use msheet_next_formula::{FormulaResolutionError, ReferenceKernelFormulaError};
use msheet_next_semantics::{
    CellAddress, DefinedNameId, RuntimeId, SemanticContractVersion, SheetId, TableColumnId,
    TableId, WorkbookVersionId,
};

use crate::RuntimeRevision;
use crate::{
    DefinedNameName, DefinedNameScope, SheetName, TableColumnName, TableDefinitionError, TableName,
};

/// Failure to construct an internally coherent workbook engine.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum EngineCreationError {
    /// The initial calculation epoch uses a different semantic contract.
    SemanticContractMismatch {
        /// Contract recorded by the canonical workbook.
        workbook: SemanticContractVersion,
        /// Contract recorded by the calculation epoch.
        epoch: SemanticContractVersion,
    },
    /// The supplied initial version leaves no identity for a next version.
    VersionIdentityExhausted,
    /// The highest initial worksheet identity leaves no identity for additions.
    SheetIdentityExhausted,
    /// The highest initial table identity leaves no identity for additions.
    TableIdentityExhausted,
    /// The highest initial table-column identity leaves no identity for additions.
    TableColumnIdentityExhausted,
}

/// Failure to prepare a complete transaction candidate.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum PrepareError {
    /// The calculation epoch uses a different semantic contract.
    SemanticContractMismatch {
        /// Contract recorded by the canonical workbook.
        workbook: SemanticContractVersion,
        /// Contract recorded by the calculation epoch.
        epoch: SemanticContractVersion,
    },
    /// This runtime exhausted its local version-identity sequence.
    VersionIdentityExhausted,
    /// This runtime exhausted its monotonic publication-revision sequence.
    RuntimeRevisionExhausted,
    /// This runtime exhausted its local worksheet-identity sequence.
    SheetIdentityExhausted,
    /// This runtime exhausted its local defined-name identity sequence.
    DefinedNameIdentityExhausted,
    /// This runtime exhausted its local table-identity sequence.
    TableIdentityExhausted,
    /// This runtime exhausted its local table-column-identity sequence.
    TableColumnIdentityExhausted,
    /// The command targets a worksheet absent from its captured base.
    UnknownSheet(SheetId),
    /// Another worksheet already owns the normalized lookup key.
    DuplicateSheetName(SheetName),
    /// The command targets a defined name absent from its captured base.
    UnknownDefinedName(DefinedNameId),
    /// The command targets a table absent from its captured base.
    UnknownTable(TableId),
    /// The command targets a column absent from the supplied table.
    UnknownTableColumn {
        /// Stable table identity.
        table_id: TableId,
        /// Stable column identity absent from that table.
        column_id: TableColumnId,
    },
    /// Another table already owns the normalized workbook-wide lookup key.
    DuplicateTableName(TableName),
    /// Another column in the same table owns the normalized lookup key.
    DuplicateTableColumnName {
        /// Stable table containing the conflict.
        table_id: TableId,
        /// Rejected canonical column spelling.
        name: TableColumnName,
    },
    /// A table definition does not satisfy the bounded header/data contract.
    InvalidTableDefinition {
        /// Allocated or existing table identity.
        table_id: TableId,
        /// Exact rejected shape invariant.
        reason: TableDefinitionError,
    },
    /// A table footprint overlaps another canonical table.
    OverlappingTable {
        /// Existing table whose footprint overlaps the request.
        existing_table_id: TableId,
    },
    /// This slice resizes only data rows while retaining the header and columns.
    UnsupportedTableResize {
        /// Stable table receiving the unsupported resize.
        table_id: TableId,
    },
    /// A formula command targeted a table header, which only accepts canonical
    /// literal column-name edits in this slice.
    FormulaInTableHeader {
        /// Stable owning table.
        table_id: TableId,
        /// Stable column whose header was targeted.
        column_id: TableColumnId,
    },
    /// A literal table-header edit could not produce a non-empty canonical name.
    InvalidTableHeaderValue {
        /// Header cell receiving the invalid value.
        address: CellAddress,
    },
    /// Excel-style generated or disambiguated header suffixes were exhausted.
    TableHeaderNameExhausted {
        /// Stable table whose column names occupy every supported suffix.
        table_id: TableId,
    },
    /// Another definition in the same scope owns the normalized lookup key.
    DuplicateDefinedName {
        /// Scope containing the conflicting definition.
        scope: DefinedNameScope,
        /// Rejected canonical name.
        name: DefinedNameName,
    },
    /// Cross-sheet copy needs a caller decision for one source local name that
    /// already exists in the destination worksheet scope.
    RangeCopyNameConflict {
        /// Source worksheet-local definition referenced contextually by copied formulas.
        source_name_id: DefinedNameId,
        /// Same-lookup destination worksheet-local definition.
        destination_name_id: DefinedNameId,
        /// Worksheet whose contextual lookup would otherwise rebind.
        destination_sheet_id: SheetId,
    },
    /// A range-copy command supplied more than one choice for one source name.
    DuplicateRangeCopyNameConflictResolution {
        /// Source definition receiving duplicate choices.
        source_name_id: DefinedNameId,
    },
    /// A supplied range-copy name-conflict choice did not correspond to a
    /// conflict in the command's captured candidate.
    UnusedRangeCopyNameConflictResolution {
        /// Source definition not consumed by conflict planning.
        source_name_id: DefinedNameId,
    },
    /// A requested copied-name spelling would still resolve to another name at
    /// the destination placement.
    RangeCopyRenameConflict {
        /// Source definition whose copied version was being renamed.
        source_name_id: DefinedNameId,
        /// Rejected replacement name.
        name: DefinedNameName,
    },
    /// A canonical workbook must retain at least one worksheet.
    CannotDeleteOnlySheet,
    /// A batch contained another batch instead of a non-batch command.
    NestedBatch,
    /// A structural edit would move authored or retained calculated state
    /// outside the coordinate domain.
    StructuralEditCoordinateOverflow(CellAddress),
    /// A structural edit cannot encode one transformed direct-cell formula reference.
    StructuralFormulaReferenceOverflow {
        /// Before-edit address of the formula whose transformed reference failed.
        formula_address: CellAddress,
    },
    /// A bounded structural edit would split one rectangular formula reference.
    StructuralEditSplitsRangeReference {
        /// Before-edit address of the formula containing the reference.
        formula_address: CellAddress,
    },
    /// A structural edit boundary crosses one retained dynamic-array footprint.
    StructuralEditSplitsSpill {
        /// Before-edit formula anchor owning the indivisible footprint.
        anchor: CellAddress,
    },
    /// This slice cannot structurally split, copy, or mutate a table footprint.
    StructuralEditTouchesTable {
        /// Stable table requiring a later table-aware policy.
        table_id: TableId,
    },
    /// Parsed formula input could not resolve against the evolving candidate.
    FormulaResolution(FormulaResolutionError),
    /// Formula meaning is outside the phase-one reference-kernel subset.
    UnsupportedFormula(ReferenceKernelFormulaError),
}

/// Failure to prepare exact publication of a retained workbook version.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum RestorationError {
    /// The retained version was issued by another runtime instance.
    ///
    /// The diagnostic IDs may be equal when a caller reused one token for two
    /// separately constructed engines.
    ForeignRuntime {
        /// Runtime receiving the restoration request.
        expected: RuntimeId,
        /// Runtime that issued the retained version.
        actual: RuntimeId,
    },
    /// This runtime exhausted its monotonic publication-revision sequence.
    RuntimeRevisionExhausted,
}

/// Failure to publish a sealed transaction.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum PublishError {
    /// The publication capability was prepared by a different runtime instance.
    ///
    /// The diagnostic IDs may be equal when a caller reused one token for two
    /// separately constructed engines.
    ForeignRuntime {
        /// Runtime receiving the publication capability.
        expected: RuntimeId,
        /// Runtime that prepared the capability.
        actual: RuntimeId,
    },
    /// The runtime advanced after the publication capability was prepared.
    StaleBase {
        /// Runtime's current published version.
        current_version: WorkbookVersionId,
        /// Version against which the capability was prepared.
        prepared_base_version: WorkbookVersionId,
        /// Runtime revision at the attempted publication.
        current_revision: RuntimeRevision,
        /// Runtime revision captured during preparation.
        prepared_base_revision: RuntimeRevision,
    },
}

macro_rules! display_with_debug {
    ($error:ty, $label:literal) => {
        impl fmt::Display for $error {
            fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                write!(formatter, "{}: {self:?}", $label)
            }
        }

        impl std::error::Error for $error {}
    };
}

display_with_debug!(EngineCreationError, "workbook engine creation failed");
display_with_debug!(PrepareError, "transaction preparation failed");
display_with_debug!(RestorationError, "version restoration preparation failed");
display_with_debug!(PublishError, "publication failed");
