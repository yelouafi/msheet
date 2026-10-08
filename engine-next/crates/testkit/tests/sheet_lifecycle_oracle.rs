//! Seeded differential command sequences for worksheet lifecycle behavior.

use std::error::Error;
use std::io;

use msheet_next_semantics::{
    CalculationEpoch, DateOrder, DateSystem, DeterministicRandomSeed, EpochId, LocaleId, RuntimeId,
    SemanticContractVersion, SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_testkit::SheetLifecycleOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

const SEED: u64 = 0x5EED_CAFE_2026_0824;
const STEPS: usize = 200;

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

fn generated_command(state: &mut u64, step: usize) -> Result<WorkbookCommand, Box<dyn Error>> {
    let first = next_random(state);
    let target = SheetId::new(u128::from((first % 16) + 1))?;
    let command = match first % 5 {
        0 => WorkbookCommand::AddSheet {
            name: SheetName::from_normalized(format!("added-{step}"))?,
        },
        1 => WorkbookCommand::RenameSheet {
            sheet_id: target,
            name: SheetName::from_normalized(format!("renamed-{}", first % 9))?,
        },
        2 => WorkbookCommand::DeleteSheet { sheet_id: target },
        3 => WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::RenameSheet {
                    sheet_id: target,
                    name: SheetName::from_normalized(format!("batch-{step}"))?,
                },
                WorkbookCommand::AddSheet {
                    name: SheetName::from_normalized(format!("batch-added-{step}"))?,
                },
            ],
        },
        _ => WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet1")?,
        },
    };
    Ok(command)
}

#[test]
fn seeded_sequences_match_the_eager_oracle() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut oracle = SheetLifecycleOracle::new(initial_sheet()?)?;
    let mut random_state = SEED;

    for step in 0..STEPS {
        let command = generated_command(&mut random_state, step)?;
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
        assert_eq!(
            engine.current_version().canonical().sheets(),
            oracle.sheets(),
            "seed {SEED}, step {step}"
        );
    }
    Ok(())
}
