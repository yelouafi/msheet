//! Composition root and centralized transaction publisher.

use std::sync::Arc;

use msheet_next_semantics::{
    CalculationEpoch, ReadIdentity, RuntimeId, WorkbookSemanticSettings, WorkbookVersionId,
};

use crate::change::ChangeSet;
use crate::error::{EngineCreationError, PrepareError, PublishError};
use crate::state::{CalculationSnapshot, CanonicalWorkbook, PreparedRuntime, WorkbookVersion};
use crate::transaction::PreparedTransaction;

/// Coherent result of one successful atomic publication.
#[derive(Clone, Debug)]
pub struct Publication {
    version: WorkbookVersion,
    change_set: ChangeSet,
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
}

/// Runtime that prepares and atomically publishes immutable workbook versions.
#[derive(Debug)]
pub struct WorkbookEngine {
    runtime_id: RuntimeId,
    current: WorkbookVersion,
    current_runtime: PreparedRuntime,
    next_version_token: Option<u128>,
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
        settings: WorkbookSemanticSettings,
        initial_epoch: CalculationEpoch,
    ) -> Result<Self, EngineCreationError> {
        if settings.contract() != initial_epoch.semantic_contract() {
            return Err(EngineCreationError::SemanticContractMismatch {
                workbook: settings.contract(),
                epoch: initial_epoch.semantic_contract(),
            });
        }
        let next_version_token = initial_version_id
            .token()
            .checked_add(1)
            .ok_or(EngineCreationError::VersionIdentityExhausted)?;
        let canonical = Arc::new(CanonicalWorkbook::new(settings));
        let calculation = Arc::new(CalculationSnapshot::new(initial_version_id, initial_epoch));
        Ok(Self {
            runtime_id,
            current: WorkbookVersion::new(initial_version_id, canonical, calculation),
            current_runtime: PreparedRuntime::new(runtime_id, initial_version_id),
            next_version_token: Some(next_version_token),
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
        let workbook_contract = self.current.canonical().settings().contract();
        if workbook_contract != epoch.semantic_contract() {
            return Err(PrepareError::SemanticContractMismatch {
                workbook: workbook_contract,
                epoch: epoch.semantic_contract(),
            });
        }
        let token = self
            .next_version_token
            .ok_or(PrepareError::VersionIdentityExhausted)?;
        let next_version_id =
            WorkbookVersionId::new(token).map_err(|_| PrepareError::VersionIdentityExhausted)?;
        Ok(PreparedTransaction::for_recalculation(
            self.runtime_id,
            &self.current,
            next_version_id,
            epoch,
        ))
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
        Ok(Publication {
            version: self.current.clone(),
            change_set: transaction.change_set,
        })
    }
}
