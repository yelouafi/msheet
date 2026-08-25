//! Deterministic observable differences between adjacent versions.

use std::collections::BTreeSet;

use msheet_next_semantics::{CalculationEpoch, CellAddress, EpochId, SheetId, WorkbookVersionId};

use crate::{CanonicalWorkbook, CellContent, SheetName};

/// One coalesced observable semantic change.
#[derive(Clone, Debug, PartialEq)]
pub enum Change {
    /// Canonical content at one positional cell differs from the base version.
    CellChanged {
        /// Stable worksheet identity and positional coordinate.
        address: CellAddress,
        /// Content observed in the base version, if present.
        previous: Option<CellContent>,
        /// Final content observed in the candidate version, if present.
        next: Option<CellContent>,
    },
    /// A worksheet was appended to canonical workbook order.
    SheetAdded {
        /// Stable identity of the added worksheet.
        sheet_id: SheetId,
        /// Final canonical name after all commands in the batch.
        name: SheetName,
        /// Final zero-based workbook position.
        index: usize,
    },
    /// A worksheet was removed from canonical workbook order.
    SheetDeleted {
        /// Stable identity of the removed worksheet.
        sheet_id: SheetId,
        /// Name observed in the base version.
        name: SheetName,
        /// Zero-based position observed in the base version.
        index: usize,
    },
    /// A retained stable worksheet identity changed canonical name.
    SheetRenamed {
        /// Stable identity of the renamed worksheet.
        sheet_id: SheetId,
        /// Name observed in the base version.
        previous_name: SheetName,
        /// Final name observed in the candidate version.
        next_name: SheetName,
    },
    /// Calculation was rebuilt for an explicit epoch.
    Recalculated {
        /// Epoch observed by the base version.
        previous_epoch_id: EpochId,
        /// Epoch observed by the next version.
        next_epoch_id: EpochId,
    },
}

/// Final deterministic difference between two adjacent published versions.
#[derive(Clone, Debug, PartialEq)]
pub struct ChangeSet {
    base_version_id: WorkbookVersionId,
    next_version_id: WorkbookVersionId,
    changes: Vec<Change>,
}

impl ChangeSet {
    pub(crate) fn between(
        base_version_id: WorkbookVersionId,
        next_version_id: WorkbookVersionId,
        base: &CanonicalWorkbook,
        candidate: &CanonicalWorkbook,
        epochs: (&CalculationEpoch, &CalculationEpoch),
    ) -> Self {
        let mut changes = deleted_sheets(base, candidate);
        changes.extend(added_and_renamed_sheets(base, candidate));
        changes.extend(changed_cells(base, candidate));
        if epochs.0 != epochs.1 {
            changes.push(Change::Recalculated {
                previous_epoch_id: epochs.0.id(),
                next_epoch_id: epochs.1.id(),
            });
        }
        Self {
            base_version_id,
            next_version_id,
            changes,
        }
    }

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

    /// Returns coalesced changes in deterministic category and workbook order.
    #[must_use]
    pub fn changes(&self) -> &[Change] {
        &self.changes
    }
}

fn changed_cells(base: &CanonicalWorkbook, candidate: &CanonicalWorkbook) -> Vec<Change> {
    candidate
        .sheets()
        .iter()
        .flat_map(|sheet| {
            let previous = base.sheet(sheet.id());
            let coordinates: BTreeSet<_> = sheet
                .cells()
                .keys()
                .chain(previous.into_iter().flat_map(|value| value.cells().keys()))
                .copied()
                .collect();
            coordinates.into_iter().filter_map(move |coordinate| {
                let previous_content = previous.and_then(|value| value.cell(coordinate));
                let next_content = sheet.cell(coordinate);
                (previous_content != next_content).then(|| Change::CellChanged {
                    address: CellAddress::new(sheet.id(), coordinate),
                    previous: previous_content.cloned(),
                    next: next_content.cloned(),
                })
            })
        })
        .collect()
}

fn deleted_sheets(base: &CanonicalWorkbook, candidate: &CanonicalWorkbook) -> Vec<Change> {
    base.sheets()
        .iter()
        .enumerate()
        .filter(|(_, sheet)| candidate.sheet(sheet.id()).is_none())
        .map(|(index, sheet)| Change::SheetDeleted {
            sheet_id: sheet.id(),
            name: sheet.name().clone(),
            index,
        })
        .collect()
}

fn added_and_renamed_sheets(
    base: &CanonicalWorkbook,
    candidate: &CanonicalWorkbook,
) -> Vec<Change> {
    candidate
        .sheets()
        .iter()
        .enumerate()
        .filter_map(|(index, sheet)| match base.sheet(sheet.id()) {
            None => Some(Change::SheetAdded {
                sheet_id: sheet.id(),
                name: sheet.name().clone(),
                index,
            }),
            Some(previous) if previous.name() != sheet.name() => Some(Change::SheetRenamed {
                sheet_id: sheet.id(),
                previous_name: previous.name().clone(),
                next_name: sheet.name().clone(),
            }),
            Some(_) => None,
        })
        .collect()
}
