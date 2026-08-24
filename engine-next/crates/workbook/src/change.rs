//! Deterministic observable differences between adjacent versions.

use msheet_next_semantics::{EpochId, WorkbookVersionId};

/// One coalesced observable semantic change.
#[derive(Clone, Debug, Eq, PartialEq)]
pub enum Change {
    /// Calculation was rebuilt for an explicit epoch.
    Recalculated {
        /// Epoch observed by the base version.
        previous_epoch_id: EpochId,
        /// Epoch observed by the next version.
        next_epoch_id: EpochId,
    },
}

/// Final deterministic difference between two adjacent published versions.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ChangeSet {
    base_version_id: WorkbookVersionId,
    next_version_id: WorkbookVersionId,
    changes: Vec<Change>,
}

impl ChangeSet {
    pub(crate) fn recalculated(
        base_version_id: WorkbookVersionId,
        next_version_id: WorkbookVersionId,
        previous_epoch_id: EpochId,
        next_epoch_id: EpochId,
    ) -> Self {
        Self {
            base_version_id,
            next_version_id,
            changes: vec![Change::Recalculated {
                previous_epoch_id,
                next_epoch_id,
            }],
        }
    }

    /// Returns the version against which the change was prepared.
    #[must_use]
    pub const fn base_version_id(&self) -> WorkbookVersionId {
        self.base_version_id
    }

    /// Returns the candidate version described by the change set.
    #[must_use]
    pub const fn next_version_id(&self) -> WorkbookVersionId {
        self.next_version_id
    }

    /// Returns the ordered, coalesced changes.
    #[must_use]
    pub fn changes(&self) -> &[Change] {
        &self.changes
    }
}
