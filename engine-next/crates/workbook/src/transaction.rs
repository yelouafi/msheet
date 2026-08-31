//! Private draft ownership and public sealed transaction capability.

use std::sync::Arc;

use msheet_next_semantics::{CalculationEpoch, WorkbookVersionId};

use crate::calculation::rebuild;
use crate::change::ChangeSet;
use crate::command::{
    CommandIdentityAllocators, CommandResult, SheetIdAllocator, WorkbookCommand, execute_command,
};
use crate::defined_name::DefinedNameIdAllocator;
use crate::error::PrepareError;
use crate::revision::PublicationGuard;
use crate::spill::SpillClaims;
use crate::state::{CanonicalWorkbook, WorkbookVersion};
use crate::table::{TableColumnIdAllocator, TableIdAllocator};

struct OwnedDraft {
    next_version_id: WorkbookVersionId,
    canonical: Arc<CanonicalWorkbook>,
    epoch: CalculationEpoch,
    sheet_ids: SheetIdAllocator,
    defined_name_ids: DefinedNameIdAllocator,
    table_ids: TableIdAllocator,
    table_column_ids: TableColumnIdAllocator,
    spill_claims: SpillClaims,
}

struct SealMetadata {
    guard: PublicationGuard,
    command_result: CommandResult,
}

pub(crate) struct CommandPreparation {
    pub(crate) transaction: TransactionPreparation,
    pub(crate) command: WorkbookCommand,
}

pub(crate) struct TransactionPreparation {
    pub(crate) guard: PublicationGuard,
    pub(crate) next_version_id: WorkbookVersionId,
    pub(crate) epoch: CalculationEpoch,
    pub(crate) identity_tokens: NextIdentityTokens,
}

#[derive(Clone, Copy)]
pub(crate) struct NextIdentityTokens {
    pub(crate) sheet: Option<u128>,
    pub(crate) defined_name: Option<u128>,
    pub(crate) table: Option<u128>,
    pub(crate) table_column: Option<u128>,
}

impl OwnedDraft {
    fn from_base(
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
            table_ids: TableIdAllocator::new(identity_tokens.table),
            table_column_ids: TableColumnIdAllocator::new(identity_tokens.table_column),
            spill_claims: base.calculation().spill_claims(),
        }
    }

    fn seal(self, base: &WorkbookVersion, metadata: SealMetadata) -> PreparedTransaction {
        let next_sheet_token = self.sheet_ids.next_token();
        let next_defined_name_token = self.defined_name_ids.next_token();
        let next_table_token = self.table_ids.next_token();
        let next_table_column_token = self.table_column_ids.next_token();
        let (calculation, dependencies) = rebuild(
            self.next_version_id,
            self.epoch,
            &self.canonical,
            &self.spill_claims,
        );
        let calculation = Arc::new(calculation);
        let candidate = WorkbookVersion::new(
            metadata.guard.runtime.clone(),
            self.next_version_id,
            self.canonical,
            calculation,
            dependencies,
        );
        let change_set = ChangeSet::between(base, &candidate);
        PreparedTransaction {
            guard: metadata.guard,
            candidate,
            change_set,
            command_result: metadata.command_result,
            next_sheet_token,
            next_defined_name_token,
            next_table_token,
            next_table_column_token,
        }
    }

    fn execute_command(&mut self, command: WorkbookCommand) -> Result<CommandResult, PrepareError> {
        execute_command(
            Arc::make_mut(&mut self.canonical),
            command,
            CommandIdentityAllocators {
                sheet: &mut self.sheet_ids,
                defined_name: &mut self.defined_name_ids,
                table: &mut self.table_ids,
                table_column: &mut self.table_column_ids,
            },
            &mut self.spill_claims,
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
    pub(crate) guard: PublicationGuard,
    pub(crate) candidate: WorkbookVersion,
    pub(crate) change_set: ChangeSet,
    pub(crate) command_result: CommandResult,
    pub(crate) next_sheet_token: Option<u128>,
    pub(crate) next_defined_name_token: Option<u128>,
    pub(crate) next_table_token: Option<u128>,
    pub(crate) next_table_column_token: Option<u128>,
}

impl PreparedTransaction {
    pub(crate) fn for_command(
        base: &WorkbookVersion,
        preparation: CommandPreparation,
    ) -> Result<Self, PrepareError> {
        let transaction = preparation.transaction;
        let mut draft = OwnedDraft::from_base(
            base,
            transaction.next_version_id,
            transaction.epoch,
            transaction.identity_tokens,
        );
        let command_result = draft.execute_command(preparation.command)?;
        Ok(draft.seal(
            base,
            SealMetadata {
                guard: transaction.guard,
                command_result,
            },
        ))
    }

    /// Returns the immutable base version identity.
    #[must_use]
    pub const fn base_version_id(&self) -> WorkbookVersionId {
        self.guard.base_version_id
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

#[cfg(test)]
mod tests;
