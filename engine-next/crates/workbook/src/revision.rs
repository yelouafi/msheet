//! Runtime-local publication sequencing.

use std::num::NonZeroU128;
use std::sync::Arc;

use msheet_next_semantics::{RuntimeId, WorkbookVersionId};

#[derive(Debug)]
struct RuntimeInstance;

/// Private, unforgeable binding to one concrete engine instance.
///
/// The public runtime ID remains useful for diagnostics and transport, but a
/// caller may construct the same ID more than once. Pointer identity on this
/// engine-owned allocation is therefore the authority for runtime locality.
#[derive(Clone, Debug)]
pub(crate) struct RuntimeBinding {
    runtime_id: RuntimeId,
    instance: Arc<RuntimeInstance>,
}

impl RuntimeBinding {
    pub(crate) fn new(runtime_id: RuntimeId) -> Self {
        Self {
            runtime_id,
            instance: Arc::new(RuntimeInstance),
        }
    }

    pub(crate) const fn runtime_id(&self) -> RuntimeId {
        self.runtime_id
    }

    pub(crate) fn is_same_instance(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.instance, &other.instance)
    }
}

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

#[derive(Clone, Debug)]
pub(crate) struct PublicationGuard {
    pub(crate) runtime: RuntimeBinding,
    pub(crate) base_version_id: WorkbookVersionId,
    pub(crate) base_revision: RuntimeRevision,
    pub(crate) next_revision: RuntimeRevision,
}

impl PublicationGuard {
    pub(crate) const fn new(
        runtime: RuntimeBinding,
        base_version_id: WorkbookVersionId,
        base_revision: RuntimeRevision,
        next_revision: RuntimeRevision,
    ) -> Self {
        Self {
            runtime,
            base_version_id,
            base_revision,
            next_revision,
        }
    }
}
