//! Sealed capability for exact retained-version restoration.

use crate::change::ChangeSet;
use crate::revision::PublicationGuard;
use crate::state::WorkbookVersion;

/// Engine-issued capability for publishing one exact retained version.
///
/// The capability owns no reconstructed or recalculated state. Publication
/// installs the retained canonical workbook, calculation snapshot, epoch, and
/// dependency index together. Its fields are private and it is consumed by
/// publication, so ordinary safe Rust cannot forge or reuse it.
#[derive(Debug)]
pub struct PreparedRestoration {
    pub(crate) guard: PublicationGuard,
    pub(crate) target: WorkbookVersion,
    pub(crate) change_set: ChangeSet,
}

impl PreparedRestoration {
    pub(crate) const fn new(
        guard: PublicationGuard,
        target: WorkbookVersion,
        change_set: ChangeSet,
    ) -> Self {
        Self {
            guard,
            target,
            change_set,
        }
    }

    /// Returns the immutable version identity current when preparation began.
    #[must_use]
    pub const fn base_version_id(&self) -> msheet_next_semantics::WorkbookVersionId {
        self.guard.base_version_id
    }

    /// Returns the retained version identity that will become current.
    #[must_use]
    pub fn target_version_id(&self) -> msheet_next_semantics::WorkbookVersionId {
        self.target.id()
    }

    /// Returns the final observable difference awaiting publication.
    #[must_use]
    pub const fn change_set(&self) -> &ChangeSet {
        &self.change_set
    }
}
