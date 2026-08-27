use std::collections::BTreeMap;

use msheet_next_formula::{
    FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula,
};
use msheet_next_semantics::{
    ArrayValue, CalculatedValue, CalculationEpoch, CellAddress, CellCoordinate, DateOrder,
    DateSystem, DeterministicRandomSeed, EpochId, LocaleId, ScalarValue, SemanticContractVersion,
    SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};

use super::{CalculationSnapshot, CanonicalWorkbook};
use crate::formula::{FormulaInterner, prepare_formula};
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

fn set_formula(canonical: &mut CanonicalWorkbook, address: CellAddress) {
    let parsed = ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Scalar(ScalarValue::Blank),
        ),
    )
    .expect("fixture formula is valid");
    let mut interner = FormulaInterner::from_canonical(canonical);
    let content = prepare_formula(&parsed, None, address, canonical, &mut interner)
        .expect("fixture formula prepares");
    canonical
        .sheet_mut(address.sheet_id())
        .expect("fixture sheet exists")
        .set_content(address.coordinate(), content);
}

fn array(rows: usize, columns: usize, value: bool) -> ArrayValue {
    ArrayValue::new(
        rows,
        columns,
        vec![ScalarValue::Boolean(value); rows * columns],
    )
    .expect("fixture array is rectangular")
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

#[test]
fn retained_claim_seed_reprojects_in_order_and_empty_seed_uses_address_order() {
    let mut canonical = CanonicalWorkbook::new(settings(), sheet(1, "sheet1"));
    let sheet_id = SheetId::new(1).expect("fixture identity is non-zero");
    let upper_right = CellAddress::new(sheet_id, CellCoordinate::new(0, 2));
    let lower_left = CellAddress::new(sheet_id, CellCoordinate::new(1, 0));
    set_formula(&mut canonical, upper_right);
    set_formula(&mut canonical, lower_left);

    let disjoint = BTreeMap::from([
        (upper_right, CalculatedValue::Array(array(1, 1, true))),
        (lower_left, CalculatedValue::Array(array(1, 1, false))),
    ]);
    let mut reverse_priority = SpillClaims::default();
    reverse_priority.note_formula_write(lower_left);
    reverse_priority.note_formula_write(upper_right);
    let retained = CalculationSnapshot::new(
        WorkbookVersionId::new(1).expect("fixture identity is non-zero"),
        epoch(),
        &canonical,
        disjoint.clone(),
        &reverse_priority,
    );
    let reprojected = CalculationSnapshot::new(
        WorkbookVersionId::new(2).expect("fixture identity is non-zero"),
        epoch(),
        &canonical,
        disjoint,
        &retained.spill_claims(),
    );

    assert_eq!(retained.spill_claim_order(), &[lower_left, upper_right]);
    assert_eq!(reprojected.spill_claim_order(), &[lower_left, upper_right]);

    let overlapping = BTreeMap::from([
        (upper_right, CalculatedValue::Array(array(3, 2, true))),
        (lower_left, CalculatedValue::Array(array(2, 4, false))),
    ]);
    let incumbent_first = CalculationSnapshot::new(
        WorkbookVersionId::new(3).expect("fixture identity is non-zero"),
        epoch(),
        &canonical,
        overlapping.clone(),
        &retained.spill_claims(),
    );
    let empty_seed = CalculationSnapshot::new(
        WorkbookVersionId::new(4).expect("fixture identity is non-zero"),
        epoch(),
        &canonical,
        overlapping,
        &SpillClaims::default(),
    );

    assert_eq!(incumbent_first.spill_claim_order(), &[lower_left]);
    assert_eq!(empty_seed.spill_claim_order(), &[upper_right]);
}
