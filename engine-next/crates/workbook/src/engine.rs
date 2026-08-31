//! Composition root and centralized transaction publisher.

use std::sync::Arc;

use msheet_next_semantics::{CalculationEpoch, RuntimeId, WorkbookVersionId};

use crate::calculation::rebuild;
use crate::change::ChangeSet;
use crate::command::{CommandResult, WorkbookCommand, validate_command_boundary};
use crate::error::{EngineCreationError, PrepareError, PublishError, RestorationError};
use crate::restoration::PreparedRestoration;
use crate::revision::{PublicationGuard, RuntimeBinding, RuntimeRevision};
use crate::spill::SpillClaims;
use crate::state::{CanonicalWorkbook, WorkbookVersion};
use crate::transaction::{
    CommandPreparation, NextIdentityTokens, PreparedTransaction, TransactionPreparation,
};

/// Coherent result of one successful atomic publication.
#[derive(Clone, Debug)]
pub struct Publication {
    version: WorkbookVersion,
    change_set: ChangeSet,
    command_result: CommandResult,
}

/// Coherent result of publishing one exact retained workbook version.
#[derive(Clone, Debug)]
pub struct RestorationPublication {
    version: WorkbookVersion,
    change_set: ChangeSet,
}

impl RestorationPublication {
    /// Returns a retained handle to the restored version.
    #[must_use]
    pub const fn version(&self) -> &WorkbookVersion {
        &self.version
    }

    /// Returns the observable difference from the previously current version.
    #[must_use]
    pub const fn change_set(&self) -> &ChangeSet {
        &self.change_set
    }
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
    runtime: RuntimeBinding,
    runtime_revision: RuntimeRevision,
    current: WorkbookVersion,
    next_version_token: Option<u128>,
    next_sheet_token: Option<u128>,
    next_defined_name_token: Option<u128>,
    next_table_token: Option<u128>,
    next_table_column_token: Option<u128>,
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
        let next_table_token = Some(
            next_identity_token(canonical.tables().iter().map(|table| table.id().token()))
                .ok_or(EngineCreationError::TableIdentityExhausted)?,
        );
        let next_table_column_token = Some(
            next_identity_token(
                canonical
                    .tables()
                    .iter()
                    .flat_map(crate::Table::columns)
                    .map(|column| column.id().token()),
            )
            .ok_or(EngineCreationError::TableColumnIdentityExhausted)?,
        );
        let (calculation, dependencies) = rebuild(
            initial_version_id,
            initial_epoch,
            &canonical,
            &SpillClaims::default(),
        );
        let calculation = Arc::new(calculation);
        let canonical = Arc::new(canonical);
        let runtime = RuntimeBinding::new(runtime_id);
        Ok(Self {
            runtime: runtime.clone(),
            runtime_revision: RuntimeRevision::INITIAL,
            current: WorkbookVersion::new(
                runtime,
                initial_version_id,
                canonical,
                calculation,
                dependencies,
            ),
            next_version_token: Some(next_version_token),
            next_sheet_token: Some(next_sheet_token),
            next_defined_name_token: Some(1),
            next_table_token,
            next_table_column_token,
        })
    }

    /// Returns this runtime's caller-supplied diagnostic and transport identity.
    ///
    /// Equal IDs do not make separately constructed engines interchangeable;
    /// prepared capabilities and retained versions remain instance-local.
    #[must_use]
    pub const fn runtime_id(&self) -> RuntimeId {
        self.runtime.runtime_id()
    }

    /// Returns the monotonic revision of this runtime's current publication.
    #[must_use]
    pub const fn runtime_revision(&self) -> RuntimeRevision {
        self.runtime_revision
    }

    /// Returns a retained handle to the current immutable version.
    #[must_use]
    pub fn current_version(&self) -> WorkbookVersion {
        self.current.clone()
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
        let command = validate_command_boundary(command)?;
        self.validate_epoch(&epoch)?;
        let guard = self
            .prepare_publication_guard()
            .ok_or(PrepareError::RuntimeRevisionExhausted)?;
        PreparedTransaction::for_command(
            &self.current,
            CommandPreparation {
                command,
                transaction: TransactionPreparation {
                    guard,
                    next_version_id: self.next_version_id()?,
                    epoch,
                    identity_tokens: NextIdentityTokens {
                        sheet: self.next_sheet_token,
                        defined_name: self.next_defined_name_token,
                        table: self.next_table_token,
                        table_column: self.next_table_column_token,
                    },
                },
            },
        )
    }

    /// Prepares exact publication of one retained version from this runtime.
    ///
    /// The retained canonical workbook, calculation snapshot, epoch, and
    /// dependency index are reused as one immutable unit. Preparation performs
    /// no parsing or recalculation and does not rewind identity allocators.
    ///
    /// # Errors
    ///
    /// Returns [`RestorationError`] when another runtime issued the version or
    /// the runtime publication-revision sequence is exhausted.
    pub fn prepare_restoration(
        &self,
        target: &WorkbookVersion,
    ) -> Result<PreparedRestoration, RestorationError> {
        if !target.belongs_to(&self.runtime) {
            return Err(RestorationError::ForeignRuntime {
                expected: self.runtime_id(),
                actual: target.runtime_id(),
            });
        }
        let guard = self
            .prepare_publication_guard()
            .ok_or(RestorationError::RuntimeRevisionExhausted)?;
        let change_set = ChangeSet::between(&self.current, target);
        Ok(PreparedRestoration::new(guard, target.clone(), change_set))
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
        self.install_publication(&transaction.guard, transaction.candidate)?;
        self.next_version_token = self.current.id().token().checked_add(1);
        self.next_sheet_token = transaction.next_sheet_token;
        self.next_defined_name_token = transaction.next_defined_name_token;
        self.next_table_token = transaction.next_table_token;
        self.next_table_column_token = transaction.next_table_column_token;
        Ok(Publication {
            version: self.current.clone(),
            change_set: transaction.change_set,
            command_result: transaction.command_result,
        })
    }

    /// Atomically publishes a prepared exact retained-version restoration.
    ///
    /// Restoration does not recalculate, mint a workbook version identity, or
    /// rewind any semantic identity allocator. The prepared capability is
    /// consumed even when publication rejects it.
    ///
    /// # Errors
    ///
    /// Returns [`PublishError`] when another runtime prepared the capability or
    /// when this runtime advanced after preparation.
    pub fn publish_restoration(
        &mut self,
        restoration: PreparedRestoration,
    ) -> Result<RestorationPublication, PublishError> {
        self.install_publication(&restoration.guard, restoration.target)?;
        Ok(RestorationPublication {
            version: self.current.clone(),
            change_set: restoration.change_set,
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

    fn prepare_publication_guard(&self) -> Option<PublicationGuard> {
        Some(PublicationGuard::new(
            self.runtime.clone(),
            self.current.id(),
            self.runtime_revision,
            self.runtime_revision.next()?,
        ))
    }

    fn install_publication(
        &mut self,
        guard: &PublicationGuard,
        version: WorkbookVersion,
    ) -> Result<(), PublishError> {
        self.validate_publication(guard)?;
        self.current = version;
        self.runtime_revision = guard.next_revision;
        Ok(())
    }

    fn validate_publication(&self, guard: &PublicationGuard) -> Result<(), PublishError> {
        if !guard.runtime.is_same_instance(&self.runtime) {
            return Err(PublishError::ForeignRuntime {
                expected: self.runtime_id(),
                actual: guard.runtime.runtime_id(),
            });
        }
        if guard.base_revision != self.runtime_revision
            || guard.base_version_id != self.current.id()
        {
            return Err(PublishError::StaleBase {
                current_version: self.current.id(),
                prepared_base_version: guard.base_version_id,
                current_revision: self.runtime_revision,
                prepared_base_revision: guard.base_revision,
            });
        }
        Ok(())
    }
}

fn next_identity_token(tokens: impl Iterator<Item = u128>) -> Option<u128> {
    tokens.max().map_or(Some(1), |token| token.checked_add(1))
}

#[cfg(test)]
mod tests;
