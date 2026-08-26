//! Private draft ownership and public sealed transaction capability.

use std::sync::Arc;

use msheet_next_semantics::{CalculationEpoch, RuntimeId, WorkbookVersionId};

use crate::calculation::rebuild;
use crate::change::ChangeSet;
use crate::command::{CommandResult, SheetIdAllocator, WorkbookCommand, execute_command};
use crate::defined_name::DefinedNameIdAllocator;
use crate::error::PrepareError;
use crate::state::{CanonicalWorkbook, WorkbookVersion};

struct OwnedDraft {
    next_version_id: WorkbookVersionId,
    canonical: Arc<CanonicalWorkbook>,
    epoch: CalculationEpoch,
    sheet_ids: SheetIdAllocator,
    defined_name_ids: DefinedNameIdAllocator,
}

struct SealMetadata {
    runtime_id: RuntimeId,
    base_version_id: WorkbookVersionId,
    command_result: CommandResult,
}

pub(crate) struct CommandPreparation {
    pub(crate) runtime_id: RuntimeId,
    pub(crate) next_version_id: WorkbookVersionId,
    pub(crate) epoch: CalculationEpoch,
    pub(crate) command: WorkbookCommand,
    pub(crate) identity_tokens: NextIdentityTokens,
}

#[derive(Clone, Copy)]
pub(crate) struct NextIdentityTokens {
    pub(crate) sheet: Option<u128>,
    pub(crate) defined_name: Option<u128>,
}

impl OwnedDraft {
    fn for_recalculation(
        base: &WorkbookVersion,
        next_version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
        identity_tokens: NextIdentityTokens,
    ) -> Self {
        Self {
            next_version_id,
            canonical: base.canonical_arc(),
            epoch,
            sheet_ids: SheetIdAllocator::new(identity_tokens.sheet),
            defined_name_ids: DefinedNameIdAllocator::new(identity_tokens.defined_name),
        }
    }

    fn seal(self, change_set: ChangeSet, metadata: SealMetadata) -> PreparedTransaction {
        let next_sheet_token = self.sheet_ids.next_token();
        let next_defined_name_token = self.defined_name_ids.next_token();
        let (calculation, dependencies) =
            rebuild(self.next_version_id, self.epoch, &self.canonical);
        let calculation = Arc::new(calculation);
        let candidate = WorkbookVersion::new(
            self.next_version_id,
            self.canonical,
            calculation,
            dependencies,
        );
        PreparedTransaction {
            runtime_id: metadata.runtime_id,
            base_version_id: metadata.base_version_id,
            candidate,
            change_set,
            command_result: metadata.command_result,
            next_sheet_token,
            next_defined_name_token,
        }
    }

    fn execute_command(&mut self, command: WorkbookCommand) -> Result<CommandResult, PrepareError> {
        execute_command(
            Arc::make_mut(&mut self.canonical),
            command,
            &mut self.sheet_ids,
            &mut self.defined_name_ids,
        )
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
    pub(crate) change_set: ChangeSet,
    pub(crate) command_result: CommandResult,
    pub(crate) next_sheet_token: Option<u128>,
    pub(crate) next_defined_name_token: Option<u128>,
}

impl PreparedTransaction {
    pub(crate) fn for_recalculation(
        runtime_id: RuntimeId,
        base: &WorkbookVersion,
        next_version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
        identity_tokens: NextIdentityTokens,
    ) -> Self {
        let change_set = ChangeSet::recalculated(
            base.id(),
            next_version_id,
            base.calculation().epoch().id(),
            epoch.id(),
        );
        OwnedDraft::for_recalculation(base, next_version_id, epoch, identity_tokens).seal(
            change_set,
            SealMetadata {
                runtime_id,
                base_version_id: base.id(),
                command_result: CommandResult::Recalculated,
            },
        )
    }

    pub(crate) fn for_command(
        base: &WorkbookVersion,
        preparation: CommandPreparation,
    ) -> Result<Self, PrepareError> {
        let mut draft = OwnedDraft::for_recalculation(
            base,
            preparation.next_version_id,
            preparation.epoch,
            preparation.identity_tokens,
        );
        let command_result = draft.execute_command(preparation.command)?;
        let change_set = ChangeSet::between(
            base.id(),
            preparation.next_version_id,
            base.canonical(),
            &draft.canonical,
            (base.calculation().epoch(), &draft.epoch),
        );
        Ok(draft.seal(
            change_set,
            SealMetadata {
                runtime_id: preparation.runtime_id,
                base_version_id: base.id(),
                command_result,
            },
        ))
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
