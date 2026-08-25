//! Private draft ownership and public sealed transaction capability.

use std::sync::Arc;

use msheet_next_semantics::{CalculationEpoch, RuntimeId, WorkbookVersionId};

use crate::calculation::rebuild;
use crate::change::ChangeSet;
use crate::command::{CommandResult, WorkbookCommand, execute_command};
use crate::error::PrepareError;
use crate::state::{CanonicalWorkbook, PreparedRuntime, WorkbookVersion};

struct OwnedDraft {
    next_version_id: WorkbookVersionId,
    canonical: Arc<CanonicalWorkbook>,
    epoch: CalculationEpoch,
}

struct SealMetadata {
    runtime_id: RuntimeId,
    base_version_id: WorkbookVersionId,
    command_result: CommandResult,
    next_sheet_token: Option<u128>,
}

pub(crate) struct CommandPreparation {
    pub(crate) runtime_id: RuntimeId,
    pub(crate) next_version_id: WorkbookVersionId,
    pub(crate) epoch: CalculationEpoch,
    pub(crate) command: WorkbookCommand,
    pub(crate) next_sheet_token: Option<u128>,
}

impl OwnedDraft {
    fn for_recalculation(
        base: &WorkbookVersion,
        next_version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
    ) -> Self {
        Self {
            next_version_id,
            canonical: base.canonical_arc(),
            epoch,
        }
    }

    fn seal(
        self,
        change_set: ChangeSet,
        metadata: SealMetadata,
    ) -> Result<PreparedTransaction, PrepareError> {
        let (calculation, prepared_runtime) = rebuild(
            metadata.runtime_id,
            self.next_version_id,
            self.epoch,
            &self.canonical,
        )
        .map_err(PrepareError::FormulaPreparation)?;
        let calculation = Arc::new(calculation);
        let candidate = WorkbookVersion::new(self.next_version_id, self.canonical, calculation);
        Ok(PreparedTransaction {
            runtime_id: metadata.runtime_id,
            base_version_id: metadata.base_version_id,
            candidate,
            prepared_runtime,
            change_set,
            command_result: metadata.command_result,
            next_sheet_token: metadata.next_sheet_token,
        })
    }

    fn canonical_mut(&mut self) -> &mut CanonicalWorkbook {
        Arc::make_mut(&mut self.canonical)
    }
}

/// Engine-issued sealed candidate for one atomic publication.
///
/// Fields are private, the type is not cloneable, and publication accepts it by
/// value. Ordinary safe Rust therefore cannot forge or reuse the capability.
///
/// ```compile_fail
/// use msheet_next_workbook::PreparedTransaction;
///
/// fn consume(_: PreparedTransaction) {}
/// fn cannot_reuse(transaction: PreparedTransaction) {
///     consume(transaction);
///     consume(transaction);
/// }
/// ```
#[derive(Debug)]
pub struct PreparedTransaction {
    pub(crate) runtime_id: RuntimeId,
    pub(crate) base_version_id: WorkbookVersionId,
    pub(crate) candidate: WorkbookVersion,
    pub(crate) prepared_runtime: PreparedRuntime,
    pub(crate) change_set: ChangeSet,
    pub(crate) command_result: CommandResult,
    pub(crate) next_sheet_token: Option<u128>,
}

impl PreparedTransaction {
    pub(crate) fn for_recalculation(
        runtime_id: RuntimeId,
        base: &WorkbookVersion,
        next_version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
        next_sheet_token: Option<u128>,
    ) -> Result<Self, PrepareError> {
        let change_set = ChangeSet::recalculated(
            base.id(),
            next_version_id,
            base.calculation().epoch().id(),
            epoch.id(),
        );
        OwnedDraft::for_recalculation(base, next_version_id, epoch).seal(
            change_set,
            SealMetadata {
                runtime_id,
                base_version_id: base.id(),
                command_result: CommandResult::Recalculated,
                next_sheet_token,
            },
        )
    }

    pub(crate) fn for_command(
        base: &WorkbookVersion,
        preparation: CommandPreparation,
    ) -> Result<Self, PrepareError> {
        let mut draft =
            OwnedDraft::for_recalculation(base, preparation.next_version_id, preparation.epoch);
        let execution = execute_command(
            draft.canonical_mut(),
            preparation.command,
            preparation.next_sheet_token,
        )?;
        let change_set = ChangeSet::between(
            base.id(),
            preparation.next_version_id,
            base.canonical(),
            &draft.canonical,
            (base.calculation().epoch().id(), draft.epoch.id()),
        );
        draft.seal(
            change_set,
            SealMetadata {
                runtime_id: preparation.runtime_id,
                base_version_id: base.id(),
                command_result: execution.result,
                next_sheet_token: execution.next_sheet_token,
            },
        )
    }

    /// Returns the immutable base version identity.
    #[must_use]
    pub const fn base_version_id(&self) -> WorkbookVersionId {
        self.base_version_id
    }

    /// Returns the final prepared change set.
    #[must_use]
    pub const fn change_set(&self) -> &ChangeSet {
        &self.change_set
    }

    /// Returns the deterministic semantic output awaiting publication.
    #[must_use]
    pub const fn command_result(&self) -> &CommandResult {
        &self.command_result
    }
}
