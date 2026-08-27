use std::collections::BTreeMap;

use msheet_next_semantics::{
    ArrayValue, CalculatedValue, CalculationEpoch, CellAddress, CellCoordinate, DateOrder,
    DateSystem, DeterministicRandomSeed, EpochId, LocaleId, ScalarValue, SemanticContractVersion,
    SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};

use super::{CalculationSnapshot, CanonicalWorkbook};
use crate::spill::SpillClaims;
use crate::{SheetName, Worksheet};

fn settings() -> WorkbookSemanticSettings {
    WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US").expect("fixture locale is valid"),
        DateOrder::MonthDayYear,
    )
}

fn sheet(token: u128, name: &str) -> Worksheet {
    Worksheet::new(
        SheetId::new(token).expect("fixture identity is non-zero"),
        SheetName::from_normalized(name).expect("fixture name is valid"),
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
fn one_cell_edit_shares_order_and_unaffected_worksheets() {
    let mut base = CanonicalWorkbook::new(settings(), sheet(1, "sheet1"));
    base.push_sheet(sheet(2, "sheet2"));
    let mut candidate = base.clone();
    candidate
        .sheet_mut(SheetId::new(1).expect("fixture identity is non-zero"))
        .expect("fixture sheet exists")
        .set_literal(CellCoordinate::new(3, 4), ScalarValue::Blank);

    assert!(base.shares_sheet_order_with(&candidate));
    assert_eq!(base.sheet_order(), candidate.sheet_order());
    assert!(
        !base.sheets()[0].shares_storage_with(&candidate.sheets()[0]),
        "the edited worksheet must become private"
    );
    assert!(
        base.sheets()[1].shares_storage_with(&candidate.sheets()[1]),
        "the unaffected worksheet must remain shared"
    );
}

#[test]
fn calculation_snapshot_separates_array_anchor_and_visible_spill_values() {
    let canonical = CanonicalWorkbook::new(settings(), sheet(1, "sheet1"));
    let sheet_id = SheetId::new(1).expect("fixture identity is non-zero");
    let anchor = CellAddress::new(sheet_id, CellCoordinate::new(2, 3));
    let child = CellAddress::new(sheet_id, CellCoordinate::new(2, 4));
    let array = ArrayValue::new(
        1,
        2,
        vec![ScalarValue::Boolean(true), ScalarValue::Boolean(false)],
    )
    .expect("fixture array is rectangular");
    let snapshot = CalculationSnapshot::new(
        WorkbookVersionId::new(1).expect("fixture identity is non-zero"),
        epoch(),
        &canonical,
        BTreeMap::from([(anchor, CalculatedValue::Array(array.clone()))]),
        &SpillClaims::default(),
    );

    assert_eq!(
        snapshot.anchor_value(anchor),
        Some(&CalculatedValue::Array(array))
    );
    assert_eq!(snapshot.anchor_value(child), None);
    assert_eq!(
        snapshot.cell_value(anchor),
        Some(&ScalarValue::Boolean(true))
    );
    assert_eq!(
        snapshot.cell_value(child),
        Some(&ScalarValue::Boolean(false))
    );
    assert_eq!(snapshot.spill_anchor(anchor), Some(anchor));
    assert_eq!(snapshot.spill_anchor(child), Some(anchor));
    assert!(!snapshot.is_spill_child(anchor));
    assert!(snapshot.is_spill_child(child));
    assert_eq!(
        snapshot.spill_footprint(anchor).map(|value| value.rows()),
        Some(1)
    );
    assert_eq!(
        snapshot
            .spill_footprint(anchor)
            .map(|value| value.columns()),
        Some(2)
    );
}
