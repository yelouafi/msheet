use std::collections::BTreeMap;
use std::error::Error;
use std::sync::Arc;

use msheet_next_formula::{
    FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula,
};
use msheet_next_semantics::{
    ArrayValue, CalculatedValue, CalculationEpoch, CellAddress, CellCoordinate, DateOrder,
    DateSystem, DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue,
    SemanticContractVersion, SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};

use super::WorkbookEngine;
use crate::calculation::rebuild;
use crate::formula::{FormulaInterner, prepare_formula};
use crate::spill::SpillClaims;
use crate::state::{CalculationSnapshot, CanonicalWorkbook, WorkbookVersion};
use crate::{Change, SheetName, Worksheet};

fn epoch() -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(1)?,
        0,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([1; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn set_formula(
    canonical: &mut CanonicalWorkbook,
    address: CellAddress,
) -> Result<(), Box<dyn Error>> {
    let parsed = ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Scalar(ScalarValue::Blank),
        ),
    )?;
    let mut interner = FormulaInterner::from_canonical(canonical);
    let content = prepare_formula(&parsed, None, address, canonical, &mut interner)?;
    canonical
        .sheet_mut(address.sheet_id())
        .ok_or("fixture sheet exists")?
        .set_content(address.coordinate(), content);
    Ok(())
}

fn canonical_with_array_anchors() -> Result<CanonicalWorkbook, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    let mut canonical = CanonicalWorkbook::new(
        settings,
        Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
    );
    set_formula(&mut canonical, address(0, 2)?)?;
    set_formula(&mut canonical, address(1, 0)?)?;
    Ok(canonical)
}

fn array(rows: usize, columns: usize, value: bool) -> Result<ArrayValue, Box<dyn Error>> {
    Ok(ArrayValue::new(
        rows,
        columns,
        vec![ScalarValue::Boolean(value); rows * columns],
    )?)
}

fn retained_version(
    engine: &WorkbookEngine,
    canonical: &CanonicalWorkbook,
    version_token: u128,
    priority: &[CellAddress],
) -> Result<WorkbookVersion, Box<dyn Error>> {
    let version_id = WorkbookVersionId::new(version_token)?;
    let calculation_epoch = epoch()?;
    let values = BTreeMap::from([
        (address(0, 2)?, CalculatedValue::Array(array(1, 1, true)?)),
        (address(1, 0)?, CalculatedValue::Array(array(1, 1, false)?)),
    ]);
    let mut claims = SpillClaims::default();
    for anchor in priority {
        claims.note_formula_write(*anchor);
    }
    let calculation = CalculationSnapshot::new(
        version_id,
        calculation_epoch.clone(),
        canonical,
        values,
        &claims,
    );
    let (_, dependencies) = rebuild(
        version_id,
        calculation_epoch,
        canonical,
        &SpillClaims::default(),
    );
    Ok(WorkbookVersion::new(
        engine.runtime.clone(),
        version_id,
        Arc::new(canonical.clone()),
        Arc::new(calculation),
        dependencies,
    ))
}

fn overlapping_projection(
    version_id: WorkbookVersionId,
    canonical: &CanonicalWorkbook,
    seed: &CalculationSnapshot,
) -> Result<CalculationSnapshot, Box<dyn Error>> {
    Ok(CalculationSnapshot::new(
        version_id,
        epoch()?,
        canonical,
        BTreeMap::from([
            (address(0, 2)?, CalculatedValue::Array(array(3, 2, true)?)),
            (address(1, 0)?, CalculatedValue::Array(array(2, 4, false)?)),
        ]),
        &seed.spill_claims(),
    ))
}

#[test]
fn restoration_reports_and_exactly_restores_claim_order_only_changes() -> Result<(), Box<dyn Error>>
{
    let canonical = canonical_with_array_anchors()?;
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(1)?,
        WorkbookVersionId::new(1)?,
        canonical.clone(),
        epoch()?,
    )?;
    let upper_right = address(0, 2)?;
    let lower_left = address(1, 0)?;
    let first = retained_version(&engine, &canonical, 2, &[upper_right, lower_left])?;
    let second = retained_version(&engine, &canonical, 3, &[lower_left, upper_right])?;
    engine.current = first.clone();
    engine.next_version_token = Some(4);

    assert_eq!(first.canonical(), second.canonical());
    assert_eq!(first.calculation().epoch(), second.calculation().epoch());
    for anchor in [upper_right, lower_left] {
        assert_eq!(
            first.calculation().cell_value(anchor),
            second.calculation().cell_value(anchor)
        );
        assert_eq!(
            first.calculation().spill_footprint(anchor),
            second.calculation().spill_footprint(anchor)
        );
    }

    let restoration = engine.prepare_restoration(&second)?;
    assert_eq!(
        restoration.change_set().changes(),
        &[Change::SpillClaimOrderChanged {
            previous: vec![upper_right, lower_left],
            next: vec![lower_left, upper_right],
        }]
    );
    let restored = engine.publish_restoration(restoration)?;
    assert_eq!(restored.version().calculation(), second.calculation());
    assert_eq!(
        restored.version().calculation().spill_claim_order(),
        &[lower_left, upper_right]
    );
    assert_eq!(
        first.calculation().spill_claim_order(),
        &[upper_right, lower_left],
        "the retained old version must remain unchanged"
    );

    let first_future =
        overlapping_projection(WorkbookVersionId::new(4)?, &canonical, first.calculation())?;
    let second_future =
        overlapping_projection(WorkbookVersionId::new(4)?, &canonical, second.calculation())?;
    assert_eq!(first_future.spill_claim_order(), &[upper_right]);
    assert_eq!(second_future.spill_claim_order(), &[lower_left]);

    let prepared_undo = engine.prepare_restoration(&first)?;
    assert_eq!(
        prepared_undo.change_set().changes(),
        &[Change::SpillClaimOrderChanged {
            previous: vec![lower_left, upper_right],
            next: vec![upper_right, lower_left],
        }]
    );
    let undo_publication = engine.publish_restoration(prepared_undo)?;
    assert_eq!(
        undo_publication.version().calculation(),
        first.calculation()
    );
    Ok(())
}
