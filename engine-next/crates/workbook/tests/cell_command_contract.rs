//! Black-box contracts for sparse typed-literal cell commands.

use std::error::Error;

use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, TimeZoneId,
    WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, Change, CommandResult, PrepareError, SheetName,
    WorkbookCommand, WorkbookEngine, Worksheet,
};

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

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    Ok(WorkbookEngine::new(
        RuntimeId::new(10)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings()?,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn address(sheet_token: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet_token)?,
        CellCoordinate::new(row, column),
    ))
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    epoch_token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let transaction = engine.prepare_command(command, epoch(epoch_token)?)?;
    Ok(engine.publish(transaction)?)
}

#[test]
fn absent_blank_and_empty_text_remain_distinct_in_canonical_and_calculated_state()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let blank = address(1, 0, 0)?;
    let empty_text = address(1, 0, 1)?;
    let absent = address(1, 0, 2)?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: blank,
                    value: ScalarValue::Blank,
                },
                WorkbookCommand::SetCellLiteral {
                    address: empty_text,
                    value: ScalarValue::Text(String::new()),
                },
            ],
        },
        2,
    )?;

    assert_eq!(
        publication.version().canonical().cell(blank),
        Some(&CellContent::Literal(ScalarValue::Blank))
    );
    assert_eq!(
        publication.version().canonical().cell(empty_text),
        Some(&CellContent::Literal(ScalarValue::Text(String::new())))
    );
    assert_eq!(publication.version().canonical().cell(absent), None);
    assert_eq!(
        publication.version().calculation().cell_value(blank),
        Some(&ScalarValue::Blank)
    );
    assert_eq!(
        publication.version().calculation().cell_value(empty_text),
        Some(&ScalarValue::Text(String::new()))
    );
    assert_eq!(publication.version().calculation().cell_value(absent), None);
    assert_eq!(
        publication.version().calculation().version_id(),
        publication.version().id()
    );
    Ok(())
}

#[test]
fn equal_epoch_ids_do_not_hide_changed_calculation_inputs() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(1, 0, 0)?;
    let changed_epoch = CalculationEpoch::new(
        EpochId::new(1)?,
        999,
        TimeZoneId::new("Africa/Casablanca")?,
        DeterministicRandomSeed::new([9; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    );
    let prepared = engine.prepare_command(
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Blank,
        },
        changed_epoch,
    )?;
    let publication = engine.publish(prepared)?;

    assert!(publication.change_set().changes().iter().any(|change| {
        matches!(
            change,
            Change::Recalculated {
                previous_epoch_id,
                next_epoch_id,
            } if previous_epoch_id == next_epoch_id
        )
    }));
    Ok(())
}

#[test]
fn clear_removes_the_sparse_entry_and_reports_a_cell_result() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(1, 4, 7)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Blank,
        },
        2,
    )?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::ClearCell { address: target },
        3,
    )?;

    assert_eq!(publication.version().canonical().cell(target), None);
    assert_eq!(publication.version().calculation().cell_value(target), None);
    assert_eq!(
        publication.command_result(),
        &CommandResult::CellCleared { address: target }
    );
    assert!(matches!(
        publication.change_set().changes().first(),
        Some(Change::CellChanged {
            address,
            previous: Some(CellContent::Literal(ScalarValue::Blank)),
            next: None,
        }) if *address == target
    ));
    Ok(())
}

#[test]
fn unknown_sheet_cell_commands_fail_without_observable_effects() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let target = address(99, 0, 0)?;
    let retained = engine.current_version();

    let set = engine.prepare_command(
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Boolean(true),
        },
        epoch(2)?,
    );
    let clear = engine.prepare_command(WorkbookCommand::ClearCell { address: target }, epoch(2)?);

    assert_eq!(
        set.err(),
        Some(PrepareError::UnknownSheet(SheetId::new(99)?))
    );
    assert_eq!(
        clear.err(),
        Some(PrepareError::UnknownSheet(SheetId::new(99)?))
    );
    assert_eq!(engine.current_version().id(), retained.id());
    Ok(())
}

#[test]
fn failing_cell_batch_discards_earlier_writes() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let valid = address(1, 2, 3)?;
    let unknown = address(99, 2, 3)?;
    let retained = engine.current_version();

    let prepared = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: valid,
                    value: ScalarValue::Boolean(true),
                },
                WorkbookCommand::ClearCell { address: unknown },
            ],
        },
        epoch(2)?,
    );

    assert_eq!(
        prepared.err(),
        Some(PrepareError::UnknownSheet(SheetId::new(99)?))
    );
    assert_eq!(engine.current_version().id(), retained.id());
    assert_eq!(engine.current_version().canonical().cell(valid), None);
    assert_eq!(
        engine.current_version().calculation().cell_value(valid),
        None
    );
    Ok(())
}

#[test]
fn repeated_batch_writes_coalesce_to_one_base_to_final_change() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(1, 8, 5)?;
    let final_value = ScalarValue::Text("final".to_owned());
    let publication = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Boolean(false),
                },
                WorkbookCommand::ClearCell { address: target },
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: final_value.clone(),
                },
            ],
        },
        2,
    )?;

    let cell_changes: Vec<_> = publication
        .change_set()
        .changes()
        .iter()
        .filter(|change| matches!(change, Change::CellChanged { .. }))
        .collect();
    assert_eq!(cell_changes.len(), 1);
    assert_eq!(
        cell_changes[0],
        &Change::CellChanged {
            address: target,
            previous: None,
            next: Some(CellContent::Literal(final_value.clone())),
        }
    );
    assert_eq!(
        publication.version().calculation().cell_value(target),
        Some(&final_value)
    );
    assert!(matches!(
        publication.command_result(),
        CommandResult::Batch(results)
            if results == &vec![
                CommandResult::CellLiteralSet { address: target },
                CommandResult::CellCleared { address: target },
                CommandResult::CellLiteralSet { address: target },
            ]
    ));
    Ok(())
}

#[test]
fn later_cell_edits_cannot_affect_retained_versions() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let target = address(1, 1, 1)?;
    let first_value = ScalarValue::Text("first".to_owned());
    let first = publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: first_value.clone(),
        },
        2,
    )?;
    let retained = first.version().clone();

    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: target,
            value: ScalarValue::Text("later".to_owned()),
        },
        3,
    )?;
    publish(
        &mut engine,
        WorkbookCommand::ClearCell { address: target },
        4,
    )?;

    assert_eq!(
        retained.canonical().cell(target),
        Some(&CellContent::Literal(first_value.clone()))
    );
    assert_eq!(
        retained.calculation().cell_value(target),
        Some(&first_value)
    );
    assert_eq!(retained.calculation().version_id(), retained.id());
    assert_eq!(engine.current_version().canonical().cell(target), None);
    Ok(())
}
