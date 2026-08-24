//! Immutable canonical, calculated, and published state.

use std::sync::Arc;

use msheet_next_semantics::{
    CalculationEpoch, RuntimeId, WorkbookSemanticSettings, WorkbookVersionId,
};

/// Authored and durable workbook meaning implemented by this milestone.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CanonicalWorkbook {
    settings: WorkbookSemanticSettings,
}

impl CanonicalWorkbook {
    pub(crate) const fn new(settings: WorkbookSemanticSettings) -> Self {
        Self { settings }
    }

    /// Returns the concrete workbook semantic settings.
    #[must_use]
    pub const fn settings(&self) -> &WorkbookSemanticSettings {
        &self.settings
    }
}

/// Immutable calculated results and epoch for one exact canonical version.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CalculationSnapshot {
    version_id: WorkbookVersionId,
    epoch: CalculationEpoch,
}

impl CalculationSnapshot {
    pub(crate) const fn new(version_id: WorkbookVersionId, epoch: CalculationEpoch) -> Self {
        Self { version_id, epoch }
    }

    /// Returns the exact workbook version matched by this snapshot.
    #[must_use]
    pub const fn version_id(&self) -> WorkbookVersionId {
        self.version_id
    }

    /// Returns the calculation epoch restored with this snapshot.
    #[must_use]
    pub const fn epoch(&self) -> &CalculationEpoch {
        &self.epoch
    }
}

#[derive(Debug)]
pub(crate) struct PublishedVersionData {
    pub(crate) id: WorkbookVersionId,
    pub(crate) canonical: Arc<CanonicalWorkbook>,
    pub(crate) calculation: Arc<CalculationSnapshot>,
}

/// Shared immutable handle to one exact published workbook version.
#[derive(Clone, Debug)]
pub struct WorkbookVersion {
    pub(crate) data: Arc<PublishedVersionData>,
}

impl WorkbookVersion {
    pub(crate) fn new(
        id: WorkbookVersionId,
        canonical: Arc<CanonicalWorkbook>,
        calculation: Arc<CalculationSnapshot>,
    ) -> Self {
        Self {
            data: Arc::new(PublishedVersionData {
                id,
                canonical,
                calculation,
            }),
        }
    }

    /// Returns this immutable version's identity.
    #[must_use]
    pub fn id(&self) -> WorkbookVersionId {
        self.data.id
    }

    /// Returns the canonical workbook paired with this version.
    #[must_use]
    pub fn canonical(&self) -> &CanonicalWorkbook {
        &self.data.canonical
    }

    /// Returns the calculated snapshot paired with this version.
    #[must_use]
    pub fn calculation(&self) -> &CalculationSnapshot {
        &self.data.calculation
    }

    pub(crate) fn canonical_arc(&self) -> Arc<CanonicalWorkbook> {
        Arc::clone(&self.data.canonical)
    }
}

#[derive(Debug)]
pub(crate) struct PreparedRuntime {
    runtime_id: RuntimeId,
    version_id: WorkbookVersionId,
}

impl PreparedRuntime {
    pub(crate) const fn new(runtime_id: RuntimeId, version_id: WorkbookVersionId) -> Self {
        Self {
            runtime_id,
            version_id,
        }
    }

    pub(crate) const fn runtime_id(&self) -> RuntimeId {
        self.runtime_id
    }

    pub(crate) const fn version_id(&self) -> WorkbookVersionId {
        self.version_id
    }
}
