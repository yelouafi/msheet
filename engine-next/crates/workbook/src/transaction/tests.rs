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

use super::{NextIdentityTokens, OwnedDraft};
use crate::calculation::rebuild;
use crate::formula::{FormulaInterner, prepare_formula};
use crate::revision::RuntimeBinding;
use crate::spill::SpillClaims;
use crate::state::{CalculationSnapshot, CanonicalWorkbook, WorkbookVersion};
use crate::{CommandResult, SheetName, WorkbookCommand, Worksheet};

fn epoch() -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(1)?,
        0,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([1; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn address(column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(0, column),
    ))
}

fn formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Scalar(ScalarValue::Blank),
        ),
    )?)
}

fn base_version() -> Result<WorkbookVersion, Box<dyn Error>> {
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
    let anchor = address(0)?;
    let mut interner = FormulaInterner::from_canonical(&canonical);
    let content = prepare_formula(&formula()?, None, anchor, &canonical, &mut interner)?;
    canonical
        .sheet_mut(anchor.sheet_id())
        .ok_or("fixture sheet exists")?
        .set_content(anchor.coordinate(), content);

    let version_id = WorkbookVersionId::new(1)?;
    let calculation_epoch = epoch()?;
    let array = ArrayValue::new(
        1,
        2,
        vec![ScalarValue::Boolean(true), ScalarValue::Boolean(false)],
    )?;
    let calculation = CalculationSnapshot::new(
        version_id,
        calculation_epoch.clone(),
        &canonical,
        BTreeMap::from([(anchor, CalculatedValue::Array(array))]),
        &SpillClaims::default(),
    );
    let (_, dependencies) = rebuild(
        version_id,
        calculation_epoch,
        &canonical,
        &SpillClaims::default(),
    );
    Ok(WorkbookVersion::new(
        RuntimeBinding::new(RuntimeId::new(1)?),
        version_id,
        Arc::new(canonical),
        Arc::new(calculation),
        dependencies,
    ))
}

#[test]
fn candidate_preparation_seeds_claims_before_ordered_child_write_and_clear()
-> Result<(), Box<dyn Error>> {
    let base = base_version()?;
    let anchor = address(0)?;
    let child = address(1)?;
    let mut draft = OwnedDraft::from_base(
        &base,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
        },
    );

    assert_eq!(draft.spill_claims.priority(), &[anchor]);
    assert_eq!(draft.spill_claims.child_owner(child), Some(anchor));
    assert_eq!(
        draft.execute_command(WorkbookCommand::ClearCell { address: child })?,
        CommandResult::CellCleared { address: child }
    );
    assert_eq!(draft.spill_claims.priority(), &[anchor]);

    assert_eq!(
        draft.execute_command(WorkbookCommand::SetCellFormula {
            address: child,
            formula: formula()?,
            presentation: None,
        })?,
        CommandResult::CellFormulaSet { address: child }
    );
    assert_eq!(draft.spill_claims.priority(), &[child]);
    assert_eq!(draft.spill_claims.child_owner(child), None);

    assert_eq!(
        draft.execute_command(WorkbookCommand::ClearCell { address: child })?,
        CommandResult::CellCleared { address: child }
    );
    assert!(draft.spill_claims.priority().is_empty());
    assert_eq!(draft.canonical.cell(child), None);
    assert_eq!(base.calculation().spill_claim_order(), &[anchor]);
    assert_eq!(base.calculation().spill_anchor(child), Some(anchor));
    Ok(())
}
