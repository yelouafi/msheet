//! Black-box contracts for worksheet commands and atomic batches.

use std::error::Error;

use msheet_next_semantics::{
    CalculationEpoch, DateOrder, DateSystem, DeterministicRandomSeed, EpochId, LocaleId, RuntimeId,
    SemanticContractVersion, SheetId, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, Change, CommandResult, PrepareError, SheetName, WorkbookCommand,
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
    let initial = Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?);
    Ok(WorkbookEngine::new(
        RuntimeId::new(10)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings()?, initial),
        epoch(1)?,
    )?)
}

fn nested_recalculation_batches(depth: usize) -> WorkbookCommand {
    let mut command = WorkbookCommand::Recalculate;
    for _ in 0..depth {
        command = WorkbookCommand::Batch {
            commands: vec![command],
        };
    }
    command
}

#[test]
fn rename_preserves_identity_and_retained_version() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let retained = engine.current_version();
    let renamed = SheetName::from_normalized("revenue")?;
    let command = WorkbookCommand::RenameSheet {
        sheet_id: SheetId::new(1)?,
        name: renamed.clone(),
    };

    let transaction = engine.prepare_command(command, epoch(2)?)?;
    let publication = engine.publish(transaction)?;

    assert_eq!(retained.canonical().sheets()[0].id(), SheetId::new(1)?);
    assert_eq!(retained.canonical().sheets()[0].name().display(), "sheet1");
    assert_eq!(
        publication.version().canonical().sheets()[0].id(),
        SheetId::new(1)?
    );
    assert_eq!(
        publication.version().canonical().sheets()[0].name(),
        &renamed
    );
    assert_eq!(
        publication.command_result(),
        &CommandResult::SheetRenamed {
            sheet_id: SheetId::new(1)?
        }
    );
    Ok(())
}

#[test]
fn duplicate_lookup_key_fails_without_consuming_identity() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let duplicate_key = msheet_next_formula::FormulaLookupName::from_normalized("sheet1")?;
    let duplicate_name = SheetName::new("SHEET1", duplicate_key)?;
    let before = engine.current_version();

    let failed = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: duplicate_name.clone(),
        },
        epoch(2)?,
    );

    assert_eq!(
        failed.err(),
        Some(PrepareError::DuplicateSheetName(duplicate_name))
    );
    assert_eq!(engine.current_version().id(), before.id());

    let added = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("sheet2")?,
        },
        epoch(2)?,
    )?;
    assert_eq!(
        added.command_result(),
        &CommandResult::SheetAdded {
            sheet_id: SheetId::new(2)?
        }
    );
    Ok(())
}

#[test]
fn deletion_rejects_unknown_and_only_sheet_targets() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;

    let unknown = engine.prepare_command(
        WorkbookCommand::DeleteSheet {
            sheet_id: SheetId::new(99)?,
        },
        epoch(2)?,
    );
    let only = engine.prepare_command(
        WorkbookCommand::DeleteSheet {
            sheet_id: SheetId::new(1)?,
        },
        epoch(2)?,
    );

    assert_eq!(
        unknown.err(),
        Some(PrepareError::UnknownSheet(SheetId::new(99)?))
    );
    assert_eq!(only.err(), Some(PrepareError::CannotDeleteOnlySheet));
    assert_eq!(engine.current_version().canonical().sheets().len(), 1);
    Ok(())
}

#[test]
fn batch_publishes_once_and_reports_only_final_differences() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let command = WorkbookCommand::Batch {
        commands: vec![
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("temporary")?,
            },
            WorkbookCommand::RenameSheet {
                sheet_id: SheetId::new(2)?,
                name: SheetName::from_normalized("final")?,
            },
            WorkbookCommand::RenameSheet {
                sheet_id: SheetId::new(1)?,
                name: SheetName::from_normalized("primary")?,
            },
        ],
    };

    let transaction = engine.prepare_command(command, epoch(2)?)?;
    let publication = engine.publish(transaction)?;
    let changes = publication.change_set().changes();

    assert_eq!(publication.version().id(), WorkbookVersionId::new(2)?);
    assert_eq!(publication.version().canonical().sheets().len(), 2);
    assert_eq!(changes.len(), 3);
    assert!(matches!(
        &changes[0],
        Change::SheetRenamed { sheet_id, next_name, .. }
            if *sheet_id == SheetId::new(1)? && next_name.display() == "primary"
    ));
    assert!(matches!(
        &changes[1],
        Change::SheetAdded { sheet_id, name, index: 1 }
            if *sheet_id == SheetId::new(2)? && name.display() == "final"
    ));
    assert!(matches!(&changes[2], Change::Recalculated { .. }));
    Ok(())
}

#[test]
fn one_batch_level_is_accepted() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let transaction = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![WorkbookCommand::Recalculate],
        },
        epoch(2)?,
    )?;

    assert_eq!(
        transaction.command_result(),
        &CommandResult::Batch(vec![CommandResult::Recalculated])
    );
    Ok(())
}

#[test]
fn nested_batch_is_rejected_before_any_outer_command_effect() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let retained = engine.current_version();
    let failed = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::AddSheet {
                    name: SheetName::from_normalized("unpublished")?,
                },
                nested_recalculation_batches(1),
            ],
        },
        epoch(2)?,
    );

    assert_eq!(failed.err(), Some(PrepareError::NestedBatch));
    assert_eq!(engine.current_version().id(), retained.id());
    assert_eq!(engine.current_version().canonical().sheets().len(), 1);

    let next = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("available")?,
        },
        epoch(2)?,
    )?;
    assert_eq!(
        next.command_result(),
        &CommandResult::SheetAdded {
            sheet_id: SheetId::new(2)?
        }
    );
    Ok(())
}

#[test]
fn deeply_nested_batch_is_rejected_and_dismantled_iteratively() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;

    let failed = engine.prepare_command(nested_recalculation_batches(32_768), epoch(2)?);

    assert_eq!(failed.err(), Some(PrepareError::NestedBatch));
    assert_eq!(engine.current_version().id(), WorkbookVersionId::new(1)?);
    Ok(())
}

#[test]
fn failing_batch_discards_candidate_and_allocations() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let command = WorkbookCommand::Batch {
        commands: vec![
            WorkbookCommand::AddSheet {
                name: SheetName::from_normalized("sheet2")?,
            },
            WorkbookCommand::RenameSheet {
                sheet_id: SheetId::new(1)?,
                name: SheetName::from_normalized("sheet2")?,
            },
        ],
    };

    let failed = engine.prepare_command(command, epoch(2)?);

    assert!(matches!(failed, Err(PrepareError::DuplicateSheetName(_))));
    assert_eq!(engine.current_version().canonical().sheets().len(), 1);
    let next = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("available")?,
        },
        epoch(2)?,
    )?;
    assert_eq!(
        next.command_result(),
        &CommandResult::SheetAdded {
            sheet_id: SheetId::new(2)?
        }
    );
    Ok(())
}

#[test]
fn equivalent_preparations_have_deterministic_results_and_changes() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let command = WorkbookCommand::AddSheet {
        name: SheetName::from_normalized("sheet2")?,
    };

    let first = engine.prepare_command(command.clone(), epoch(2)?)?;
    let second = engine.prepare_command(command, epoch(2)?)?;

    assert_eq!(first.command_result(), second.command_result());
    assert_eq!(first.change_set(), second.change_set());
    Ok(())
}
