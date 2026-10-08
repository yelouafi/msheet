//! Seeded differential coverage for bounded upward cell deletion.

use std::error::Error;
use std::io;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind,
    ParsedCellReference, ParsedFormula, ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, TimeZoneId,
    WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, DefinedNameName, DefinedNameScope, SheetName, WorkbookCommand,
    WorkbookEngine, Worksheet,
};

const SEED: u64 = 0x1A5E_2705_0828_0027;
const STEPS: usize = 180;
const CHECKED_ROWS: u32 = 256;
const CHECKED_COLUMNS: u32 = 8;

fn settings() -> Result<WorkbookSemanticSettings, Box<dyn Error>> {
    Ok(WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    ))
}

fn epoch(token: u128) -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(token)?,
        i64::try_from(token)?,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([u8::try_from(token % 256)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn initial_sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    Ok(WorkbookEngine::new(
        RuntimeId::new(88)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial_sheet()?),
        epoch(1)?,
    )?)
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn reference_formula(
    row: AxisReference,
    column: AxisReference,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                ParsedSheetReference::Current,
                row,
                column,
            ))),
        ),
    )?)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn insertion(random: u64) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::InsertCellsDown {
        sheet_id: SheetId::new(1)?,
        start_row: u32::try_from((random >> 24) % 20)?,
        count: NonZeroU32::new(u32::try_from(((random >> 32) % 2) + 1)?)
            .ok_or("generated shift is non-zero")?,
        start_column: u32::try_from((random >> 40) % 5)?,
        column_count: NonZeroU32::new(u32::try_from(((random >> 48) % 3) + 1)?)
            .ok_or("generated lane is non-zero")?,
    })
}

fn deletion(random: u64) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::DeleteCellsUp {
        sheet_id: SheetId::new(1)?,
        start_row: u32::try_from((random >> 24) % 20)?,
        count: NonZeroU32::new(u32::try_from(((random >> 32) % 2) + 1)?)
            .ok_or("generated shift is non-zero")?,
        start_column: u32::try_from((random >> 40) % 5)?,
        column_count: NonZeroU32::new(u32::try_from(((random >> 48) % 3) + 1)?)
            .ok_or("generated lane is non-zero")?,
    })
}

fn generated_command(state: &mut u64, step: usize) -> Result<WorkbookCommand, Box<dyn Error>> {
    let random = next_random(state);
    let row = u32::try_from((random >> 8) % 24)?;
    let column = u32::try_from((random >> 16) % u64::from(CHECKED_COLUMNS))?;
    let target = address(row, column)?;
    Ok(match random % 10 {
        0 | 1 => deletion(random)?,
        2 => insertion(random)?,
        3 => WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Text(format!("value-{step}")),
        },
        4 => WorkbookCommand::ClearCell { address: target },
        5 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: reference_formula(
                AxisReference::Absolute(u32::try_from((random >> 32) % 24)?),
                AxisReference::Absolute(u32::try_from(
                    (random >> 40) % u64::from(CHECKED_COLUMNS),
                )?),
            )?,
        },
        6 => WorkbookCommand::SetCellFormula {
            address: target,
            formula: reference_formula(
                AxisReference::Relative(i32::try_from((random >> 32) % 9)? - 4),
                AxisReference::Relative(i32::try_from((random >> 40) % 7)? - 3),
            )?,
        },
        7 => WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Boolean(step.is_multiple_of(2)),
                },
                deletion(random)?,
            ],
        },
        8 => WorkbookCommand::Batch {
            commands: vec![
                deletion(random)?,
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Boolean(step.is_multiple_of(2)),
                },
            ],
        },
        _ => WorkbookCommand::Recalculate,
    })
}

fn compare_state(
    engine: &WorkbookEngine,
    oracle: &EagerWorkbookOracle,
    step: usize,
) -> Result<(), Box<dyn Error>> {
    let version = engine.current_version();
    assert_eq!(version.canonical().defined_names(), oracle.defined_names());
    for row in 0..CHECKED_ROWS {
        for column in 0..CHECKED_COLUMNS {
            let address = address(row, column)?;
            assert!(
                oracle.content_matches(address, version.canonical().cell(address)),
                "canonical divergence at seed {SEED}, step {step}, address {address:?}"
            );
            assert_eq!(
                version.calculation().cell_value(address),
                oracle.calculated_value(address),
                "calculation divergence at seed {SEED}, step {step}, address {address:?}"
            );
            assert_eq!(
                version.precedents(address),
                oracle.precedents(address),
                "precedent divergence at seed {SEED}, step {step}, address {address:?}"
            );
        }
    }
    Ok(())
}

#[test]
fn seeded_bounded_deletions_match_the_independent_eager_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let setup = WorkbookCommand::Batch {
        commands: vec![
            WorkbookCommand::SetCellLiteral {
                address: address(3, 2)?,
                value: ScalarValue::Text("named".to_owned()),
            },
            WorkbookCommand::DefineName {
                name: DefinedNameName::from_normalized("named")?,
                scope: DefinedNameScope::Workbook,
                target: address(3, 2)?,
            },
        ],
    };
    let setup_epoch = epoch(2)?;
    let expected = oracle.apply(setup.clone(), &setup_epoch)?;
    let prepared = engine.prepare_command(setup, setup_epoch)?;
    assert_eq!(prepared.command_result(), &expected);
    engine.publish(prepared)?;

    let mut random_state = SEED;
    for step in 0..STEPS {
        let command = generated_command(&mut random_state, step)?;
        let calculation_epoch = epoch(u128::try_from(step)? + 3)?;
        let retained = engine.current_version();
        let expected = oracle.apply(command.clone(), &calculation_epoch);
        let actual = engine.prepare_command(command, calculation_epoch);
        match (actual, expected) {
            (Ok(prepared), Ok(expected_result)) => {
                assert_eq!(prepared.command_result(), &expected_result);
                engine.publish(prepared)?;
            }
            (Err(actual), Err(expected)) => {
                assert_eq!(actual, expected, "seed {SEED}, step {step}");
                assert_eq!(engine.current_version().id(), retained.id());
            }
            (actual, expected) => {
                return Err(io::Error::other(format!(
                    "oracle divergence at seed {SEED}, step {step}: engine={actual:?}, oracle={expected:?}"
                ))
                .into());
            }
        }
        compare_state(&engine, &oracle, step)?;
    }
    Ok(())
}
