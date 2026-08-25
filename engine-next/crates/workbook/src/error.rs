//! Typed failures at engine construction, preparation, and publication.

use std::fmt;

use msheet_next_formula::{
    CanonicalValidationError, DirectCellFormulaError, FormulaBindingError, FormulaPreparationError,
};
use msheet_next_semantics::{RuntimeId, SemanticContractVersion, SheetId, WorkbookVersionId};

use crate::SheetName;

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
    /// Initial canonical formula preparation failed.
    FormulaPreparation(FormulaPreparationError),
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
    /// This runtime exhausted its local worksheet-identity sequence.
    SheetIdentityExhausted,
    /// The command targets a worksheet absent from its captured base.
    UnknownSheet(SheetId),
    /// Another worksheet already owns the normalized lookup key.
    DuplicateSheetName(SheetName),
    /// A canonical workbook must retain at least one worksheet.
    CannotDeleteOnlySheet,
    /// An unbound formula could not be bound against the candidate workbook.
    FormulaBinding(FormulaBindingError),
    /// Direct canonical formula input failed candidate-time validation.
    CanonicalFormulaValidation(CanonicalValidationError),
    /// Formula meaning is outside the direct-cell-reference arithmetic subset.
    UnsupportedFormula(DirectCellFormulaError),
    /// Candidate-time placement preparation failed.
    FormulaPreparation(FormulaPreparationError),
}

/// Failure to publish a sealed transaction.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum PublishError {
    /// The transaction was prepared by a different runtime.
    ForeignRuntime {
        /// Runtime receiving the transaction.
        expected: RuntimeId,
        /// Runtime that prepared the transaction.
        actual: RuntimeId,
    },
    /// The runtime advanced after the transaction was prepared.
    StaleBaseVersion {
        /// Runtime's current published version.
        current: WorkbookVersionId,
        /// Version against which the transaction was prepared.
        transaction_base: WorkbookVersionId,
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
display_with_debug!(PublishError, "transaction publication failed");
