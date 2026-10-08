use std::collections::BTreeMap;
use std::error::Error;
use std::num::NonZeroU32;
use std::sync::Arc;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedCellReference, ParsedFormula, ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    ArrayValue, CalculatedValue, CalculationEpoch, CellAddress, CellCoordinate, CellRange,
    DateOrder, DateSystem, DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue,
    SemanticContractVersion, SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};

use super::{NextIdentityTokens, OwnedDraft};
use crate::calculation::rebuild;
use crate::formula::prepare_formula;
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

fn address_on(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn single_cell_range(address: CellAddress) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        address.sheet_id(),
        address.coordinate(),
        CellCoordinate::new(
            address.coordinate().row() + 1,
            address.coordinate().column() + 1,
        ),
    )?)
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
    let content = prepare_formula(&formula()?, anchor, &canonical)?;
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

fn overlapping_move_base_version() -> Result<WorkbookVersion, Box<dyn Error>> {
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
    let incumbent = address_on(1, 5, 5)?;
    let moved = address_on(1, 10, 10)?;
    for anchor in [incumbent, moved] {
        let content = prepare_formula(&formula()?, anchor, &canonical)?;
        canonical
            .sheet_mut(anchor.sheet_id())
            .ok_or("fixture sheet exists")?
            .set_content(anchor.coordinate(), content);
    }

    let array = ArrayValue::new(
        3,
        3,
        (0..9)
            .map(|index| ScalarValue::Text(index.to_string()))
            .collect(),
    )?;
    let version_id = WorkbookVersionId::new(1)?;
    let calculation_epoch = epoch()?;
    let calculation = CalculationSnapshot::new(
        version_id,
        calculation_epoch.clone(),
        &canonical,
        BTreeMap::from([
            (incumbent, CalculatedValue::Array(array.clone())),
            (moved, CalculatedValue::Array(array)),
        ]),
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

fn structural_base_version() -> Result<WorkbookVersion, Box<dyn Error>> {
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
    canonical.push_sheet(Worksheet::new(
        SheetId::new(2)?,
        SheetName::from_normalized("references")?,
    ));
    canonical.push_sheet(Worksheet::new(
        SheetId::new(3)?,
        SheetName::from_normalized("unrelated")?,
    ));

    let target = address_on(1, 2, 2)?;
    canonical
        .sheet_mut(target.sheet_id())
        .ok_or("fixture target sheet exists")?
        .set_literal(target.coordinate(), ScalarValue::Boolean(true));
    let formula_address = address_on(2, 0, 0)?;
    let parsed = ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                ParsedSheetReference::Named(FormulaLookupName::from_normalized("sheet1")?),
                AxisReference::Absolute(2),
                AxisReference::Absolute(2),
            ))),
        ),
    )?;
    let content = prepare_formula(&parsed, formula_address, &canonical)?;
    canonical
        .sheet_mut(formula_address.sheet_id())
        .ok_or("fixture reference sheet exists")?
        .set_content(formula_address.coordinate(), content);
    let unrelated = address_on(3, 4, 4)?;
    canonical
        .sheet_mut(unrelated.sheet_id())
        .ok_or("fixture unrelated sheet exists")?
        .set_literal(unrelated.coordinate(), ScalarValue::Boolean(false));

    let version_id = WorkbookVersionId::new(1)?;
    let calculation_epoch = epoch()?;
    let (calculation, dependencies) = rebuild(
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

#[allow(
    clippy::too_many_lines,
    reason = "the exhaustive structural command fixture keeps every command identity visible"
)]
fn structural_commands(
    sheet_id: SheetId,
) -> Result<[(&'static str, WorkbookCommand); 9], Box<dyn Error>> {
    Ok([
        (
            "insert rows",
            WorkbookCommand::InsertRows {
                sheet_id,
                start_row: 1,
                count: NonZeroU32::MIN,
            },
        ),
        (
            "delete rows",
            WorkbookCommand::DeleteRows {
                sheet_id,
                start_row: 2,
                count: NonZeroU32::MIN,
            },
        ),
        (
            "insert columns",
            WorkbookCommand::InsertColumns {
                sheet_id,
                start_column: 1,
                count: NonZeroU32::MIN,
            },
        ),
        (
            "delete columns",
            WorkbookCommand::DeleteColumns {
                sheet_id,
                start_column: 2,
                count: NonZeroU32::MIN,
            },
        ),
        (
            "insert cells down",
            WorkbookCommand::InsertCellsDown {
                sheet_id,
                start_row: 1,
                count: NonZeroU32::MIN,
                start_column: 2,
                column_count: NonZeroU32::MIN,
            },
        ),
        (
            "insert cells right",
            WorkbookCommand::InsertCellsRight {
                sheet_id,
                start_row: 2,
                row_count: NonZeroU32::MIN,
                start_column: 1,
                count: NonZeroU32::MIN,
            },
        ),
        (
            "delete cells up",
            WorkbookCommand::DeleteCellsUp {
                sheet_id,
                start_row: 2,
                count: NonZeroU32::MIN,
                start_column: 2,
                column_count: NonZeroU32::MIN,
            },
        ),
        (
            "delete cells left",
            WorkbookCommand::DeleteCellsLeft {
                sheet_id,
                start_row: 2,
                row_count: NonZeroU32::MIN,
                start_column: 2,
                count: NonZeroU32::MIN,
            },
        ),
        (
            "move range",
            WorkbookCommand::MoveRange {
                source: CellRange::new(
                    sheet_id,
                    CellCoordinate::new(2, 2),
                    CellCoordinate::new(3, 3),
                )?,
                target_start: CellAddress::new(sheet_id, CellCoordinate::new(4, 4)),
            },
        ),
    ])
}

fn structurally_noop_commands(sheet_id: SheetId) -> Result<[WorkbookCommand; 9], Box<dyn Error>> {
    Ok([
        WorkbookCommand::InsertRows {
            sheet_id,
            start_row: 10,
            count: NonZeroU32::MIN,
        },
        WorkbookCommand::DeleteRows {
            sheet_id,
            start_row: 10,
            count: NonZeroU32::MIN,
        },
        WorkbookCommand::InsertColumns {
            sheet_id,
            start_column: 10,
            count: NonZeroU32::MIN,
        },
        WorkbookCommand::DeleteColumns {
            sheet_id,
            start_column: 10,
            count: NonZeroU32::MIN,
        },
        WorkbookCommand::InsertCellsDown {
            sheet_id,
            start_row: 10,
            count: NonZeroU32::MIN,
            start_column: 10,
            column_count: NonZeroU32::MIN,
        },
        WorkbookCommand::InsertCellsRight {
            sheet_id,
            start_row: 10,
            row_count: NonZeroU32::MIN,
            start_column: 10,
            count: NonZeroU32::MIN,
        },
        WorkbookCommand::DeleteCellsUp {
            sheet_id,
            start_row: 10,
            count: NonZeroU32::MIN,
            start_column: 10,
            column_count: NonZeroU32::MIN,
        },
        WorkbookCommand::DeleteCellsLeft {
            sheet_id,
            start_row: 10,
            row_count: NonZeroU32::MIN,
            start_column: 10,
            count: NonZeroU32::MIN,
        },
        WorkbookCommand::MoveRange {
            source: CellRange::new(
                sheet_id,
                CellCoordinate::new(10, 10),
                CellCoordinate::new(11, 11),
            )?,
            target_start: CellAddress::new(sheet_id, CellCoordinate::new(10, 10)),
        },
    ])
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
            table: Some(1),
            table_column: Some(1),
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

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one candidate test keeps the measured Excel spill-owner matrix together"
)]
fn range_move_uses_excel_spill_owner_semantics_in_the_candidate() -> Result<(), Box<dyn Error>> {
    let anchor = address(0)?;
    let child = address(1)?;
    let remote = address(3)?;

    let mut child_source = OwnedDraft::from_base(
        &base_version()?,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
            table: Some(1),
            table_column: Some(1),
        },
    );
    child_source.execute_command(WorkbookCommand::MoveRange {
        source: single_cell_range(child)?,
        target_start: remote,
    })?;
    assert!(child_source.canonical.cell(anchor).is_some());
    assert_eq!(child_source.canonical.cell(remote), None);
    assert_eq!(child_source.spill_claims.priority(), &[anchor]);
    assert_eq!(child_source.spill_claims.child_owner(child), Some(anchor));

    let mut anchor_source = OwnedDraft::from_base(
        &base_version()?,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
            table: Some(1),
            table_column: Some(1),
        },
    );
    anchor_source.execute_command(WorkbookCommand::MoveRange {
        source: single_cell_range(anchor)?,
        target_start: remote,
    })?;
    let moved_child = address(4)?;
    assert_eq!(anchor_source.canonical.cell(anchor), None);
    assert!(anchor_source.canonical.cell(remote).is_some());
    assert_eq!(anchor_source.spill_claims.priority(), &[remote]);
    assert_eq!(
        anchor_source.spill_claims.child_owner(moved_child),
        Some(remote)
    );

    let mut blank_destination = OwnedDraft::from_base(
        &base_version()?,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
            table: Some(1),
            table_column: Some(1),
        },
    );
    blank_destination.execute_command(WorkbookCommand::MoveRange {
        source: single_cell_range(remote)?,
        target_start: child,
    })?;
    assert_eq!(blank_destination.spill_claims.priority(), &[anchor]);
    assert_eq!(
        blank_destination.spill_claims.child_owner(child),
        Some(anchor)
    );

    let mut written_destination = OwnedDraft::from_base(
        &base_version()?,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
            table: Some(1),
            table_column: Some(1),
        },
    );
    written_destination.execute_command(WorkbookCommand::SetCellLiteral {
        address: remote,
        value: ScalarValue::Text("blocker".to_owned()),
    })?;
    written_destination.execute_command(WorkbookCommand::MoveRange {
        source: single_cell_range(remote)?,
        target_start: child,
    })?;
    assert!(written_destination.spill_claims.priority().is_empty());
    assert_eq!(written_destination.spill_claims.child_owner(child), None);
    assert!(written_destination.canonical.cell(anchor).is_some());
    assert_eq!(
        written_destination
            .canonical
            .cell(child)
            .and_then(|content| content.as_literal()),
        Some(&ScalarValue::Text("blocker".to_owned()))
    );

    let mut blank_over_anchor = OwnedDraft::from_base(
        &base_version()?,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
            table: Some(1),
            table_column: Some(1),
        },
    );
    blank_over_anchor.execute_command(WorkbookCommand::MoveRange {
        source: single_cell_range(remote)?,
        target_start: anchor,
    })?;
    assert_eq!(blank_over_anchor.canonical.cell(anchor), None);
    assert!(blank_over_anchor.spill_claims.priority().is_empty());
    Ok(())
}

#[test]
fn range_move_keeps_retained_priority_for_overlapping_child_write_and_clear()
-> Result<(), Box<dyn Error>> {
    let base = overlapping_move_base_version()?;
    let incumbent = address_on(1, 5, 5)?;
    let old_moved = address_on(1, 10, 10)?;
    let moved = address_on(1, 3, 6)?;
    let overlap = address_on(1, 5, 6)?;
    assert_eq!(
        base.calculation().spill_claim_order(),
        &[incumbent, old_moved]
    );

    let mut draft = OwnedDraft::from_base(
        &base,
        WorkbookVersionId::new(2)?,
        epoch()?,
        NextIdentityTokens {
            sheet: Some(2),
            defined_name: Some(1),
            table: Some(1),
            table_column: Some(1),
        },
    );
    draft.execute_command(WorkbookCommand::MoveRange {
        source: single_cell_range(old_moved)?,
        target_start: moved,
    })?;
    assert_eq!(draft.spill_claims.priority(), &[incumbent, moved]);
    assert_eq!(draft.spill_claims.child_owner(overlap), Some(incumbent));

    draft.execute_command(WorkbookCommand::SetCellLiteral {
        address: overlap,
        value: ScalarValue::Text("temporary blocker".to_owned()),
    })?;
    assert_eq!(draft.spill_claims.priority(), &[moved]);
    draft.execute_command(WorkbookCommand::ClearCell { address: overlap })?;
    assert_eq!(draft.spill_claims.priority(), &[moved]);

    let array = ArrayValue::new(
        3,
        3,
        (0..9)
            .map(|index| ScalarValue::Text(index.to_string()))
            .collect(),
    )?;
    let projection = CalculationSnapshot::new(
        WorkbookVersionId::new(2)?,
        epoch()?,
        &draft.canonical,
        BTreeMap::from([
            (incumbent, CalculatedValue::Array(array.clone())),
            (moved, CalculatedValue::Array(array)),
        ]),
        &draft.spill_claims,
    );

    assert_eq!(
        projection.cell_value(incumbent),
        Some(&ScalarValue::Error(
            msheet_next_semantics::SpreadsheetError::Spill
        ))
    );
    assert_eq!(projection.spill_anchor(overlap), Some(moved));
    assert_eq!(projection.spill_claim_order(), &[moved]);
    Ok(())
}

#[test]
fn structural_commands_rewrite_cross_sheet_formulas_and_preserve_unrelated_content()
-> Result<(), Box<dyn Error>> {
    let formula_address = address_on(2, 0, 0)?;

    for (label, command) in structural_commands(SheetId::new(1)?)? {
        let base = structural_base_version()?;
        let mut draft = OwnedDraft::from_base(
            &base,
            WorkbookVersionId::new(2)?,
            epoch()?,
            NextIdentityTokens {
                sheet: Some(4),
                defined_name: Some(1),
                table: Some(1),
                table_column: Some(1),
            },
        );

        draft.execute_command(command)?;

        assert_ne!(
            base.canonical().cell(formula_address),
            draft.canonical.cell(formula_address),
            "{label} must transform the cross-sheet formula"
        );
        assert_eq!(
            base.canonical().sheets()[2],
            draft.canonical.sheets()[2],
            "{label} must preserve unrelated worksheet content"
        );
    }
    Ok(())
}

#[test]
fn structurally_noop_commands_preserve_canonical_content() -> Result<(), Box<dyn Error>> {
    for command in structurally_noop_commands(SheetId::new(1)?)? {
        let base = structural_base_version()?;
        let mut draft = OwnedDraft::from_base(
            &base,
            WorkbookVersionId::new(2)?,
            epoch()?,
            NextIdentityTokens {
                sheet: Some(4),
                defined_name: Some(1),
                table: Some(1),
                table_column: Some(1),
            },
        );

        draft.execute_command(command)?;

        assert_eq!(base.canonical(), draft.canonical.as_ref());
    }
    Ok(())
}
