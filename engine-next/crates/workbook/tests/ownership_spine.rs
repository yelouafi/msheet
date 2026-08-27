//! Black-box contracts for immutable versions and sealed publication.

use std::error::Error;

use msheet_next_semantics::{
    CalculationEpoch, DateOrder, DateSystem, DeterministicRandomSeed, EpochId, LocaleId, RuntimeId,
    SemanticContractVersion, SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, Change, CommandResult, PublishError, SheetName, WorkbookCommand,
    WorkbookEngine, Worksheet,
};

fn settings() -> Result<WorkbookSemanticSettings, Box<dyn Error>> {
    Ok(WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    ))
}

fn epoch(token: u128, timestamp: i64) -> Result<CalculationEpoch, Box<dyn Error>> {
    Ok(CalculationEpoch::new(
        EpochId::new(token)?,
        timestamp,
        TimeZoneId::new("UTC")?,
        DeterministicRandomSeed::new([u8::try_from(token)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}

fn engine(runtime_token: u128) -> Result<WorkbookEngine, Box<dyn Error>> {
    let canonical = CanonicalWorkbook::new(
        settings()?,
        Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(runtime_token)?,
        WorkbookVersionId::new(1)?,
        canonical,
        epoch(1, 1_000)?,
    )?)
}

#[test]
fn retained_versions_never_observe_later_publications() -> Result<(), Box<dyn Error>> {
    let mut engine = engine(10)?;
    let retained = engine.current_version();
    let transaction = engine.prepare_command(WorkbookCommand::Recalculate, epoch(2, 2_000)?)?;
    let publication = engine.publish(transaction)?;

    assert_ne!(retained.id(), publication.version().id());
    assert_eq!(publication.command_result(), &CommandResult::Recalculated);
    assert_eq!(
        publication.change_set().changes(),
        &[Change::Recalculated {
            previous_epoch_id: EpochId::new(1)?,
            next_epoch_id: EpochId::new(2)?,
        }]
    );
    assert_eq!(retained.calculation().epoch().id(), EpochId::new(1)?);
    assert_eq!(
        retained.calculation().epoch().timestamp_milliseconds(),
        1_000
    );
    assert_eq!(
        publication
            .version()
            .calculation()
            .epoch()
            .timestamp_milliseconds(),
        2_000
    );
    assert_eq!(retained.canonical(), publication.version().canonical());
    Ok(())
}

#[test]
fn stale_transactions_fail_before_publication() -> Result<(), Box<dyn Error>> {
    let mut engine = engine(10)?;
    let first = engine.prepare_command(WorkbookCommand::Recalculate, epoch(2, 2_000)?)?;
    let stale = engine.prepare_command(WorkbookCommand::Recalculate, epoch(3, 3_000)?)?;
    let stale_base_revision = engine.runtime_revision();
    engine.publish(first)?;
    let current_before_failure = engine.current_version();
    let current_revision = engine.runtime_revision();

    let result = engine.publish(stale);

    assert_eq!(
        result.err(),
        Some(PublishError::StaleBase {
            current_version: current_before_failure.id(),
            prepared_base_version: WorkbookVersionId::new(1)?,
            current_revision,
            prepared_base_revision: stale_base_revision,
        })
    );
    assert_eq!(engine.current_version().id(), current_before_failure.id());
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .epoch()
            .timestamp_milliseconds(),
        2_000
    );
    Ok(())
}

#[test]
fn foreign_transactions_cannot_publish() -> Result<(), Box<dyn Error>> {
    let first_engine = engine(10)?;
    let mut other_engine = engine(20)?;
    let transaction =
        first_engine.prepare_command(WorkbookCommand::Recalculate, epoch(2, 2_000)?)?;
    let other_before_failure = other_engine.current_version();

    let result = other_engine.publish(transaction);

    assert_eq!(
        result.err(),
        Some(PublishError::ForeignRuntime {
            expected: RuntimeId::new(20)?,
            actual: RuntimeId::new(10)?,
        })
    );
    assert_eq!(
        other_engine.current_version().id(),
        other_before_failure.id()
    );
    Ok(())
}

#[test]
fn reused_runtime_id_does_not_transfer_prepared_transactions() -> Result<(), Box<dyn Error>> {
    let first_engine = engine(10)?;
    let mut other_engine = engine(10)?;
    let transaction =
        first_engine.prepare_command(WorkbookCommand::Recalculate, epoch(2, 2_000)?)?;
    let other_before_failure = other_engine.current_version();
    let other_revision = other_engine.runtime_revision();

    assert_eq!(
        other_engine.publish(transaction).err(),
        Some(PublishError::ForeignRuntime {
            expected: RuntimeId::new(10)?,
            actual: RuntimeId::new(10)?,
        })
    );
    assert_eq!(
        other_engine.current_version().id(),
        other_before_failure.id()
    );
    assert_eq!(other_engine.runtime_revision(), other_revision);
    Ok(())
}

#[test]
fn prepared_change_set_is_tied_to_base_and_candidate() -> Result<(), Box<dyn Error>> {
    let engine = engine(10)?;
    let base = engine.current_version();
    let transaction = engine.prepare_command(WorkbookCommand::Recalculate, epoch(2, 2_000)?)?;

    assert_eq!(transaction.base_version_id(), base.id());
    assert_eq!(transaction.change_set().base_version_id(), base.id());
    assert_ne!(transaction.change_set().next_version_id(), base.id());
    assert_eq!(transaction.change_set().changes().len(), 1);
    Ok(())
}
