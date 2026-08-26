//! Runtime-local publication sequencing.

use std::num::NonZeroU128;

use msheet_next_semantics::{RuntimeId, WorkbookVersionId};

/// Monotonic revision of one runtime's publication state.
///
/// Unlike [`WorkbookVersionId`], this revision never moves backward when the
/// runtime restores an older retained workbook version. It therefore prevents
/// stale prepared work from becoming current again after undo followed by redo.
#[derive(Clone, Copy, Debug, Eq, Hash, Ord, PartialEq, PartialOrd)]
pub struct RuntimeRevision(NonZeroU128);

impl RuntimeRevision {
    pub(crate) const INITIAL: Self = Self(NonZeroU128::MIN);

    /// Returns the opaque monotonic token for diagnostics.
    #[must_use]
    pub const fn token(self) -> u128 {
        self.0.get()
    }

    pub(crate) const fn next(self) -> Option<Self> {
        match self.0.get().checked_add(1) {
            Some(token) => match NonZeroU128::new(token) {
                Some(token) => Some(Self(token)),
                None => None,
            },
            None => None,
        }
    }
}

#[derive(Clone, Copy, Debug)]
pub(crate) struct PublicationGuard {
    pub(crate) runtime_id: RuntimeId,
    pub(crate) base_version_id: WorkbookVersionId,
    pub(crate) base_revision: RuntimeRevision,
    pub(crate) next_revision: RuntimeRevision,
}

impl PublicationGuard {
    pub(crate) const fn new(
        runtime_id: RuntimeId,
        base_version_id: WorkbookVersionId,
        base_revision: RuntimeRevision,
        next_revision: RuntimeRevision,
    ) -> Self {
        Self {
            runtime_id,
            base_version_id,
            base_revision,
            next_revision,
        }
    }
}
