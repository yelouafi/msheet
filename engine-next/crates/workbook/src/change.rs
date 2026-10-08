//! Deterministic observable differences between adjacent versions.

use std::collections::BTreeSet;

use msheet_next_semantics::{
    CellAddress, DefinedNameId, EpochId, ScalarValue, SheetId, TableId, WorkbookVersionId,
};

use crate::{
    CalculationSnapshot, CanonicalWorkbook, CellContent, DefinedNameName, DefinedNameScope,
    DefinedNameTarget, SheetName, SpillFootprint, Table, WorkbookVersion,
};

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
    /// Calculated scalar output at one positional cell differs from the base version.
    CalculatedCellChanged {
        /// Stable worksheet identity and positional coordinate.
        address: CellAddress,
        /// Calculated output observed in the base version, if present.
        previous: Option<ScalarValue>,
        /// Final calculated output observed in the candidate version, if present.
        next: Option<ScalarValue>,
    },
    /// A calculated array anchor added, removed, or resized its derived spill
    /// footprint.
    SpillFootprintChanged {
        /// Canonical result address that owns the footprint.
        anchor: CellAddress,
        /// Footprint observed in the base version, if successfully projected.
        previous: Option<SpillFootprint>,
        /// Footprint observed in the candidate version, if successfully projected.
        next: Option<SpillFootprint>,
    },
    /// Successful spill precedence changed even though the currently visible
    /// values and footprints may be identical.
    SpillClaimOrderChanged {
        /// Successful anchor order observed in the base version.
        previous: Vec<CellAddress>,
        /// Successful anchor order observed in the candidate version.
        next: Vec<CellAddress>,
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
    /// A defined name was added to canonical state.
    DefinedNameAdded {
        /// Stable identity of the new definition.
        name_id: DefinedNameId,
        /// Final canonical spelling.
        name: DefinedNameName,
        /// Lookup scope of the definition.
        scope: DefinedNameScope,
        /// Final direct-cell target.
        target: DefinedNameTarget,
    },
    /// A defined name was removed from canonical state.
    DefinedNameDeleted {
        /// Stable identity of the removed definition.
        name_id: DefinedNameId,
        /// Canonical spelling observed in the base version.
        name: DefinedNameName,
        /// Lookup scope observed in the base version.
        scope: DefinedNameScope,
        /// Direct-cell target observed in the base version.
        target: DefinedNameTarget,
    },
    /// A retained defined-name identity changed canonical spelling.
    DefinedNameRenamed {
        /// Stable identity of the renamed definition.
        name_id: DefinedNameId,
        /// Spelling observed in the base version.
        previous_name: DefinedNameName,
        /// Final spelling observed in the candidate version.
        next_name: DefinedNameName,
    },
    /// A retained definition's direct-cell target changed structurally.
    DefinedNameTargetChanged {
        /// Stable identity of the retained definition.
        name_id: DefinedNameId,
        /// Target observed in the base version.
        previous: DefinedNameTarget,
        /// Final target observed in the candidate version.
        next: DefinedNameTarget,
    },
    /// A canonical table was added.
    TableAdded {
        /// Final canonical table definition.
        table: Table,
    },
    /// A canonical table was removed.
    TableDeleted {
        /// Canonical table definition observed in the base version.
        table: Table,
    },
    /// A retained table identity changed name, footprint, or column spelling.
    TableChanged {
        /// Stable retained table identity.
        table_id: TableId,
        /// Complete definition observed in the base version.
        previous: Table,
        /// Final complete definition.
        next: Table,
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
    pub(crate) fn between(base: &WorkbookVersion, candidate: &WorkbookVersion) -> Self {
        let base_canonical = base.canonical();
        let candidate_canonical = candidate.canonical();
        let mut changes = deleted_sheets(base_canonical, candidate_canonical);
        changes.extend(added_and_renamed_sheets(
            base_canonical,
            candidate_canonical,
        ));
        changes.extend(deleted_defined_names(base_canonical, candidate_canonical));
        changes.extend(added_and_changed_defined_names(
            base_canonical,
            candidate_canonical,
        ));
        changes.extend(deleted_tables(base_canonical, candidate_canonical));
        changes.extend(added_and_changed_tables(
            base_canonical,
            candidate_canonical,
        ));
        changes.extend(changed_cells(base_canonical, candidate_canonical));
        changes.extend(changed_calculated_cells(
            base.calculation(),
            candidate.calculation(),
        ));
        changes.extend(changed_spill_footprints(
            base.calculation(),
            candidate.calculation(),
        ));
        if base.calculation().spill_claim_order() != candidate.calculation().spill_claim_order() {
            changes.push(Change::SpillClaimOrderChanged {
                previous: base.calculation().spill_claim_order().to_vec(),
                next: candidate.calculation().spill_claim_order().to_vec(),
            });
        }
        if base.calculation().epoch() != candidate.calculation().epoch() {
            changes.push(Change::Recalculated {
                previous_epoch_id: base.calculation().epoch().id(),
                next_epoch_id: candidate.calculation().epoch().id(),
            });
        }
        Self {
            base_version_id: base.id(),
            next_version_id: candidate.id(),
            changes,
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

fn deleted_tables(base: &CanonicalWorkbook, candidate: &CanonicalWorkbook) -> Vec<Change> {
    base.tables()
        .iter()
        .filter(|table| candidate.table(table.id()).is_none())
        .cloned()
        .map(|table| Change::TableDeleted { table })
        .collect()
}

fn added_and_changed_tables(
    base: &CanonicalWorkbook,
    candidate: &CanonicalWorkbook,
) -> Vec<Change> {
    candidate
        .tables()
        .iter()
        .filter_map(|table| match base.table(table.id()) {
            None => Some(Change::TableAdded {
                table: table.clone(),
            }),
            Some(previous) if previous != table => Some(Change::TableChanged {
                table_id: table.id(),
                previous: previous.clone(),
                next: table.clone(),
            }),
            Some(_) => None,
        })
        .collect()
}

fn changed_spill_footprints(
    base: &CalculationSnapshot,
    candidate: &CalculationSnapshot,
) -> Vec<Change> {
    let anchors: BTreeSet<_> = base
        .spill_anchors()
        .chain(candidate.spill_anchors())
        .collect();
    anchors
        .into_iter()
        .filter_map(|anchor| {
            let previous = base.spill_footprint(anchor).copied();
            let next = candidate.spill_footprint(anchor).copied();
            (previous != next).then_some(Change::SpillFootprintChanged {
                anchor,
                previous,
                next,
            })
        })
        .collect()
}

fn changed_calculated_cells(
    base: &CalculationSnapshot,
    candidate: &CalculationSnapshot,
) -> Vec<Change> {
    let addresses: BTreeSet<_> = base.addresses().chain(candidate.addresses()).collect();
    addresses
        .into_iter()
        .filter_map(|address| {
            let previous = base.cell_value(address);
            let next = candidate.cell_value(address);
            (previous != next).then(|| Change::CalculatedCellChanged {
                address,
                previous: previous.cloned(),
                next: next.cloned(),
            })
        })
        .collect()
}

fn deleted_defined_names(base: &CanonicalWorkbook, candidate: &CanonicalWorkbook) -> Vec<Change> {
    base.defined_names()
        .iter()
        .filter(|name| candidate.defined_name(name.id()).is_none())
        .map(|name| Change::DefinedNameDeleted {
            name_id: name.id(),
            name: name.name().clone(),
            scope: name.scope(),
            target: name.target(),
        })
        .collect()
}

fn added_and_changed_defined_names(
    base: &CanonicalWorkbook,
    candidate: &CanonicalWorkbook,
) -> Vec<Change> {
    candidate
        .defined_names()
        .iter()
        .flat_map(|name| match base.defined_name(name.id()) {
            None => vec![Change::DefinedNameAdded {
                name_id: name.id(),
                name: name.name().clone(),
                scope: name.scope(),
                target: name.target(),
            }],
            Some(previous) => {
                let mut changes = Vec::new();
                if previous.name() != name.name() {
                    changes.push(Change::DefinedNameRenamed {
                        name_id: name.id(),
                        previous_name: previous.name().clone(),
                        next_name: name.name().clone(),
                    });
                }
                if previous.target() != name.target() {
                    changes.push(Change::DefinedNameTargetChanged {
                        name_id: name.id(),
                        previous: previous.target(),
                        next: name.target(),
                    });
                }
                changes
            }
        })
        .collect()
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

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use msheet_next_semantics::{
        ArrayValue, CalculatedValue, CalculationEpoch, CellAddress, CellCoordinate, DateOrder,
        DateSystem, DeterministicRandomSeed, EpochId, LocaleId, ScalarValue,
        SemanticContractVersion, SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
    };

    use super::{Change, changed_calculated_cells, changed_spill_footprints};
    use crate::spill::SpillClaims;
    use crate::{CalculationSnapshot, CanonicalWorkbook, SheetName, Worksheet};

    fn canonical() -> CanonicalWorkbook {
        CanonicalWorkbook::new(
            WorkbookSemanticSettings::new(
                SemanticContractVersion::MsheetFormulaV1,
                DateSystem::Excel1900,
                LocaleId::new("en-US").expect("fixture locale is valid"),
                DateOrder::MonthDayYear,
            ),
            Worksheet::new(
                SheetId::new(1).expect("fixture identity is non-zero"),
                SheetName::from_normalized("sheet1").expect("fixture name is valid"),
            ),
        )
    }

    fn epoch() -> CalculationEpoch {
        CalculationEpoch::new(
            EpochId::new(1).expect("fixture identity is non-zero"),
            0,
            TimeZoneId::new("UTC").expect("fixture time zone is valid"),
            DeterministicRandomSeed::new([1; 32]),
            SemanticContractVersion::MsheetFormulaV1,
        )
    }

    #[test]
    fn scalar_to_equal_one_cell_array_reports_the_new_footprint() {
        let canonical = canonical();
        let anchor = CellAddress::new(
            SheetId::new(1).expect("fixture identity is non-zero"),
            CellCoordinate::new(0, 0),
        );
        let base = CalculationSnapshot::new(
            WorkbookVersionId::new(1).expect("fixture identity is non-zero"),
            epoch(),
            &canonical,
            BTreeMap::from([(anchor, CalculatedValue::Scalar(ScalarValue::Boolean(true)))]),
            &SpillClaims::default(),
        );
        let array = ArrayValue::new(1, 1, vec![ScalarValue::Boolean(true)])
            .expect("fixture array is rectangular");
        let candidate = CalculationSnapshot::new(
            WorkbookVersionId::new(2).expect("fixture identity is non-zero"),
            epoch(),
            &canonical,
            BTreeMap::from([(anchor, CalculatedValue::Array(array))]),
            &SpillClaims::default(),
        );

        assert!(changed_calculated_cells(&base, &candidate).is_empty());
        assert!(matches!(
            changed_spill_footprints(&base, &candidate).as_slice(),
            [Change::SpillFootprintChanged {
                anchor: changed_anchor,
                previous: None,
                next: Some(footprint),
            }] if *changed_anchor == anchor && footprint.rows() == 1 && footprint.columns() == 1
        ));
    }
}
