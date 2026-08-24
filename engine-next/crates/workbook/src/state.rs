//! Immutable canonical, calculated, and published state.

use std::sync::Arc;

use msheet_next_semantics::{
    CalculationEpoch, RuntimeId, WorkbookSemanticSettings, WorkbookVersionId,
};

use crate::{SheetName, Worksheet};

/// Authored and durable workbook meaning implemented by this milestone.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CanonicalWorkbook {
    settings: WorkbookSemanticSettings,
    sheets: Vec<Worksheet>,
}

impl CanonicalWorkbook {
    /// Constructs a canonical workbook with its required initial worksheet.
    #[must_use]
    pub fn new(settings: WorkbookSemanticSettings, initial_sheet: Worksheet) -> Self {
        Self {
            settings,
            sheets: vec![initial_sheet],
        }
    }

    /// Returns the concrete workbook semantic settings.
    #[must_use]
    pub const fn settings(&self) -> &WorkbookSemanticSettings {
        &self.settings
    }

    /// Returns worksheets in canonical workbook order.
    #[must_use]
    pub fn sheets(&self) -> &[Worksheet] {
        &self.sheets
    }

    /// Returns a worksheet by stable identity.
    #[must_use]
    pub fn sheet(&self, sheet_id: msheet_next_semantics::SheetId) -> Option<&Worksheet> {
        self.sheets.iter().find(|sheet| sheet.id() == sheet_id)
    }

    pub(crate) fn push_sheet(&mut self, sheet: Worksheet) {
        self.sheets.push(sheet);
    }

    pub(crate) fn rename_sheet(
        &mut self,
        sheet_id: msheet_next_semantics::SheetId,
        name: SheetName,
    ) {
        if let Some(sheet) = self.sheets.iter_mut().find(|sheet| sheet.id() == sheet_id) {
            sheet.rename(name);
        }
    }

    pub(crate) fn remove_sheet(&mut self, sheet_id: msheet_next_semantics::SheetId) {
        if let Some(index) = self.sheets.iter().position(|sheet| sheet.id() == sheet_id) {
            self.sheets.remove(index);
        }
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
