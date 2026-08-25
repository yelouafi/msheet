//! Composition root and centralized transaction publisher.

use std::sync::Arc;

use msheet_next_semantics::{CalculationEpoch, ReadIdentity, RuntimeId, WorkbookVersionId};

use crate::calculation::rebuild;
use crate::change::ChangeSet;
use crate::command::{CommandResult, WorkbookCommand};
use crate::error::{EngineCreationError, PrepareError, PublishError};
use crate::state::{CanonicalWorkbook, PreparedRuntime, WorkbookVersion};
use crate::transaction::{CommandPreparation, PreparedTransaction};

/// Coherent result of one successful atomic publication.
#[derive(Clone, Debug)]
pub struct Publication {
    version: WorkbookVersion,
    change_set: ChangeSet,
    command_result: CommandResult,
}

impl Publication {
    /// Returns a retained handle to the newly published version.
    #[must_use]
    pub const fn version(&self) -> &WorkbookVersion {
        &self.version
    }

    /// Returns the final observable difference from the base version.
    #[must_use]
    pub const fn change_set(&self) -> &ChangeSet {
        &self.change_set
    }

    /// Returns the deterministic semantic result of the published command.
    #[must_use]
    pub const fn command_result(&self) -> &CommandResult {
        &self.command_result
    }
}

/// Runtime that prepares and atomically publishes immutable workbook versions.
#[derive(Debug)]
pub struct WorkbookEngine {
    runtime_id: RuntimeId,
    current: WorkbookVersion,
    current_runtime: PreparedRuntime,
    next_version_token: Option<u128>,
    next_sheet_token: Option<u128>,
}

impl WorkbookEngine {
    /// Constructs a runtime with one coherent initial published version.
    ///
    /// # Errors
    ///
    /// Returns [`EngineCreationError`] when the workbook and epoch semantic
    /// contracts differ or the initial identity cannot have a successor.
    pub fn new(
        runtime_id: RuntimeId,
        initial_version_id: WorkbookVersionId,
        canonical: CanonicalWorkbook,
        initial_epoch: CalculationEpoch,
    ) -> Result<Self, EngineCreationError> {
        if canonical.settings().contract() != initial_epoch.semantic_contract() {
            return Err(EngineCreationError::SemanticContractMismatch {
                workbook: canonical.settings().contract(),
                epoch: initial_epoch.semantic_contract(),
            });
        }
        let next_version_token = initial_version_id
            .token()
            .checked_add(1)
            .ok_or(EngineCreationError::VersionIdentityExhausted)?;
        let next_sheet_token = canonical
            .sheet_order()
            .iter()
            .map(|sheet_id| sheet_id.token())
            .max()
            .and_then(|token| token.checked_add(1))
            .ok_or(EngineCreationError::SheetIdentityExhausted)?;
        let (calculation, current_runtime) =
            rebuild(runtime_id, initial_version_id, initial_epoch, &canonical)
                .map_err(EngineCreationError::FormulaPreparation)?;
        let calculation = Arc::new(calculation);
        let canonical = Arc::new(canonical);
        Ok(Self {
            runtime_id,
            current: WorkbookVersion::new(initial_version_id, canonical, calculation),
            current_runtime,
            next_version_token: Some(next_version_token),
            next_sheet_token: Some(next_sheet_token),
        })
    }

    /// Returns this runtime's identity.
    #[must_use]
    pub const fn runtime_id(&self) -> RuntimeId {
        self.runtime_id
    }

    /// Returns a retained handle to the current immutable version.
    #[must_use]
    pub fn current_version(&self) -> WorkbookVersion {
        self.current.clone()
    }

    /// Returns the exact identity against which current references may read.
    #[must_use]
    pub const fn current_read_identity(&self) -> ReadIdentity {
        ReadIdentity::new(
            self.current_runtime.runtime_id(),
            self.current_runtime.version_id(),
        )
    }

    /// Returns exact direct-cell precedents rebuilt for the current version.
    #[must_use]
    pub fn current_precedents(
        &self,
        address: msheet_next_semantics::CellAddress,
    ) -> &[msheet_next_semantics::CellAddress] {
        self.current_runtime.precedents(address)
    }

    /// Returns exact direct-cell dependents rebuilt for the current version.
    #[must_use]
    pub fn current_dependents(
        &self,
        address: msheet_next_semantics::CellAddress,
    ) -> &[msheet_next_semantics::CellAddress] {
        self.current_runtime.dependents(address)
    }

    /// Returns the number of formula placements rebuilt for the current version.
    #[must_use]
    pub fn current_formula_count(&self) -> usize {
        self.current_runtime.formula_count()
    }

    /// Fully prepares and seals a deterministic recalculation transaction.
    ///
    /// # Errors
    ///
    /// Returns [`PrepareError`] when the epoch contract differs from the
    /// workbook or the local version sequence is exhausted.
    pub fn prepare_recalculation(
        &self,
        epoch: CalculationEpoch,
    ) -> Result<PreparedTransaction, PrepareError> {
        self.validate_epoch(&epoch)?;
        let next_version_id = self.next_version_id()?;
        PreparedTransaction::for_recalculation(
            self.runtime_id,
            &self.current,
            next_version_id,
            epoch,
            self.next_sheet_token,
        )
    }

    /// Prepares a typed command against one captured immutable base version.
    ///
    /// # Errors
    ///
    /// Returns [`PrepareError`] when deterministic inputs, command
    /// preconditions, or identity allocation are invalid. Failure leaves the
    /// published runtime unchanged.
    pub fn prepare_command(
        &self,
        command: WorkbookCommand,
        epoch: CalculationEpoch,
    ) -> Result<PreparedTransaction, PrepareError> {
        self.validate_epoch(&epoch)?;
        PreparedTransaction::for_command(
            &self.current,
            CommandPreparation {
                runtime_id: self.runtime_id,
                next_version_id: self.next_version_id()?,
                epoch,
                command,
                next_sheet_token: self.next_sheet_token,
            },
        )
    }

    /// Atomically publishes a sealed transaction and consumes its capability.
    ///
    /// # Errors
    ///
    /// Returns [`PublishError`] when another runtime prepared the transaction
    /// or when its captured base version is no longer current.
    pub fn publish(
        &mut self,
        transaction: PreparedTransaction,
    ) -> Result<Publication, PublishError> {
        if transaction.runtime_id != self.runtime_id {
            return Err(PublishError::ForeignRuntime {
                expected: self.runtime_id,
                actual: transaction.runtime_id,
            });
        }
        if transaction.base_version_id != self.current.id() {
            return Err(PublishError::StaleBaseVersion {
                current: self.current.id(),
                transaction_base: transaction.base_version_id,
            });
        }
        self.current = transaction.candidate;
        self.current_runtime = transaction.prepared_runtime;
        self.next_version_token = self.current.id().token().checked_add(1);
        self.next_sheet_token = transaction.next_sheet_token;
        Ok(Publication {
            version: self.current.clone(),
            change_set: transaction.change_set,
            command_result: transaction.command_result,
        })
    }

    fn validate_epoch(&self, epoch: &CalculationEpoch) -> Result<(), PrepareError> {
        let workbook = self.current.canonical().settings().contract();
        if workbook == epoch.semantic_contract() {
            Ok(())
        } else {
            Err(PrepareError::SemanticContractMismatch {
                workbook,
                epoch: epoch.semantic_contract(),
            })
        }
    }

    fn next_version_id(&self) -> Result<WorkbookVersionId, PrepareError> {
        let token = self
            .next_version_token
            .ok_or(PrepareError::VersionIdentityExhausted)?;
        WorkbookVersionId::new(token).map_err(|_| PrepareError::VersionIdentityExhausted)
    }
}
