//! Private draft ownership and public sealed transaction capability.

use std::sync::Arc;

use msheet_next_semantics::{CalculationEpoch, RuntimeId, WorkbookVersionId};

use crate::change::ChangeSet;
use crate::state::{CalculationSnapshot, CanonicalWorkbook, PreparedRuntime, WorkbookVersion};

struct OwnedDraft {
    next_version_id: WorkbookVersionId,
    canonical: Arc<CanonicalWorkbook>,
    calculation: Arc<CalculationSnapshot>,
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
            calculation: Arc::new(CalculationSnapshot::new(next_version_id, epoch)),
        }
    }

    fn seal(
        self,
        runtime_id: RuntimeId,
        base_version_id: WorkbookVersionId,
        change_set: ChangeSet,
    ) -> PreparedTransaction {
        let prepared_runtime = PreparedRuntime::new(runtime_id, self.next_version_id);
        let candidate =
            WorkbookVersion::new(self.next_version_id, self.canonical, self.calculation);
        PreparedTransaction {
            runtime_id,
            base_version_id,
            candidate,
            prepared_runtime,
            change_set,
        }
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
}

impl PreparedTransaction {
    pub(crate) fn for_recalculation(
        runtime_id: RuntimeId,
        base: &WorkbookVersion,
        next_version_id: WorkbookVersionId,
        epoch: CalculationEpoch,
    ) -> Self {
        let change_set = ChangeSet::recalculated(
            base.id(),
            next_version_id,
            base.calculation().epoch().id(),
            epoch.id(),
        );
        OwnedDraft::for_recalculation(base, next_version_id, epoch).seal(
            runtime_id,
            base.id(),
            change_set,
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
}
