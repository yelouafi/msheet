//! Seeded differential command sequences for sparse typed-literal cells.

use std::collections::BTreeSet;
use std::error::Error;
use std::io;

use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, TimeZoneId,
    WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, PrepareError, SheetName, WorkbookCommand, WorkbookEngine,
    Worksheet,
};

const SEED: u64 = 0xCE11_5EED_2026_0825;
const STEPS: usize = 220;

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
        DeterministicRandomSeed::new([u8::try_from(token)?; 32]),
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
        RuntimeId::new(10)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial_sheet()?),
        epoch(1)?,
    )?)
}

fn next_random(state: &mut u64) -> u64 {
    *state = state
        .wrapping_mul(6_364_136_223_846_793_005)
        .wrapping_add(1_442_695_040_888_963_407);
    *state
}

fn generated_command(
    state: &mut u64,
    step: usize,
) -> Result<(WorkbookCommand, Vec<CellAddress>), Box<dyn Error>> {
    let random = next_random(state);
    let sheet_id = SheetId::new(u128::from((random % 14) + 1))?;
    let coordinate = CellCoordinate::new(
        u32::try_from((random >> 8) % 12)?,
        u32::try_from((random >> 16) % 9)?,
    );
    let address = CellAddress::new(sheet_id, coordinate);
    let (command, touched) = match random % 9 {
        0 => (
            WorkbookCommand::SetCellLiteral {
                address,
                value: ScalarValue::Blank,
            },
            vec![address],
        ),
        1 => (
            WorkbookCommand::SetCellLiteral {
                address,
                value: ScalarValue::Text(String::new()),
            },
            vec![address],
        ),
        2 => (
            WorkbookCommand::SetCellLiteral {
                address,
                value: ScalarValue::Boolean(random & 1 == 0),
            },
            vec![address],
        ),
        3 => (WorkbookCommand::ClearCell { address }, vec![address]),
        4 => (
            WorkbookCommand::Batch {
                commands: vec![
                    WorkbookCommand::SetCellLiteral {
                        address,
                        value: ScalarValue::Text("intermediate".to_owned()),
                    },
                    WorkbookCommand::ClearCell { address },
                    WorkbookCommand::SetCellLiteral {
                        address,
                        value: ScalarValue::Text(format!("final-{step}")),
                    },
                ],
            },
            vec![address],
        ),
        5 => (
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized(format!("added-{step}"))?,
            },
            Vec::new(),
        ),
        6 => (
            WorkbookCommand::RenameSheet {
                sheet_id,
                name: SheetName::from_normalized(format!("renamed-{step}"))?,
            },
            Vec::new(),
        ),
        7 => (WorkbookCommand::DeleteSheet { sheet_id }, Vec::new()),
        _ => (
            WorkbookCommand::Batch {
                commands: vec![
                    WorkbookCommand::ClearCell { address },
                    WorkbookCommand::SetCellLiteral {
                        address,
                        value: ScalarValue::Text(format!("batch-{step}")),
                    },
                ],
            },
            vec![address],
        ),
    };
    Ok((command, touched))
}

fn nested_batch_with_leading_sheet(depth: usize) -> Result<WorkbookCommand, Box<dyn Error>> {
    let mut nested = WorkbookCommand::Recalculate;
    for _ in 0..depth {
        nested = WorkbookCommand::Batch {
            commands: vec![nested],
        };
    }
    Ok(WorkbookCommand::Batch {
        commands: vec![
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("must-not-exist")?,
            },
            nested,
        ],
    })
}

#[test]
fn nested_batches_match_the_oracle_error_without_effects() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let retained = engine.current_version();
    let calculation_epoch = epoch(2)?;

    let actual = engine
        .prepare_command(
            nested_batch_with_leading_sheet(32_768)?,
            calculation_epoch.clone(),
        )
        .err();
    let expected = oracle
        .apply(nested_batch_with_leading_sheet(32_768)?, &calculation_epoch)
        .err();

    assert_eq!(actual, Some(PrepareError::NestedBatch));
    assert_eq!(expected, actual);
    assert_eq!(engine.current_version().id(), retained.id());
    assert_eq!(engine.current_version().canonical().sheets().len(), 1);
    assert_eq!(oracle.sheets().len(), 1);
    assert!(oracle.cells().is_empty());

    let followup_epoch = epoch(3)?;
    let expected = oracle.apply(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("available")?,
        },
        &followup_epoch,
    )?;
    let transaction = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("available")?,
        },
        followup_epoch,
    )?;
    assert_eq!(transaction.command_result(), &expected);
    assert_eq!(
        transaction.command_result(),
        &msheet_next_workbook::CommandResult::SheetAdded {
            sheet_id: SheetId::new(2)?,
        }
    );
    engine.publish(transaction)?;
    assert_eq!(engine.current_version().canonical().sheets().len(), 2);
    assert_eq!(oracle.sheets().len(), 2);
    Ok(())
}

#[test]
fn seeded_cell_sequences_match_the_eager_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = EagerWorkbookOracle::new(initial_sheet()?)?;
    let mut random_state = SEED;
    let mut touched = BTreeSet::new();

    for step in 0..STEPS {
        let (command, command_addresses) = generated_command(&mut random_state, step)?;
        touched.extend(command_addresses);
        let retained = engine.current_version();
        let calculation_epoch = epoch(u128::try_from(step)? + 2)?;
        let expected = oracle.apply(command.clone(), &calculation_epoch);
        let prepared = engine.prepare_command(command, calculation_epoch);

        match (prepared, expected) {
            (Ok(transaction), Ok(expected_result)) => {
                let publication = engine.publish(transaction)?;
                assert_eq!(
                    publication.command_result(),
                    &expected_result,
                    "seed {SEED}, step {step}"
                );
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

        let version = engine.current_version();
        let actual_sheets: Vec<_> = version
            .canonical()
            .sheets()
            .iter()
            .map(|sheet| (sheet.id(), sheet.name()))
            .collect();
        let expected_sheets: Vec<_> = oracle
            .sheets()
            .iter()
            .map(|sheet| (sheet.id(), sheet.name()))
            .collect();
        assert_eq!(actual_sheets, expected_sheets);
        assert_eq!(version.calculation().version_id(), version.id());
        for address in &touched {
            let expected_value = oracle.cell(*address);
            assert_eq!(
                version
                    .canonical()
                    .cell(*address)
                    .and_then(CellContent::as_literal),
                expected_value,
                "canonical divergence at seed {SEED}, step {step}, address {address:?}"
            );
            assert_eq!(
                version.calculation().cell_value(*address),
                expected_value,
                "calculation divergence at seed {SEED}, step {step}, address {address:?}"
            );
        }
    }
    Ok(())
}
