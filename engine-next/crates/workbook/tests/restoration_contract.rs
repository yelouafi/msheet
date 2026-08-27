//! Black-box contracts for exact retained-version restoration.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaNode, FormulaNodeId, FormulaNodeKind,
    ParsedCellReference, ParsedFormula, ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, TimeZoneId,
    WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, Change, CommandResult, DefinedNameName, DefinedNameScope, PublishError,
    RestorationError, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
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

fn engine(runtime_token: u128) -> Result<WorkbookEngine, Box<dyn Error>> {
    Ok(WorkbookEngine::new(
        RuntimeId::new(runtime_token)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings()?,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    epoch_token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let prepared = engine.prepare_command(command, epoch(epoch_token)?)?;
    Ok(engine.publish(prepared)?)
}

fn direct_reference_formula(row: u32, column: u32) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                ParsedSheetReference::Current,
                AxisReference::Absolute(row),
                AxisReference::Absolute(column),
            ))),
        ),
    )?)
}

#[test]
fn undo_and_redo_publish_the_exact_retained_versions() -> Result<(), Box<dyn Error>> {
    let mut engine = engine(10)?;
    let initial = engine.current_version();
    let target = address(0, 0)?;
    let dependent = address(0, 1)?;
    let edited = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: target,
                    value: ScalarValue::Text("edited".to_owned()),
                },
                WorkbookCommand::SetCellFormula {
                    address: dependent,
                    formula: direct_reference_formula(0, 0)?,
                    presentation: None,
                },
            ],
        },
        2,
    )?
    .version()
    .clone();

    let undo = engine.prepare_restoration(&initial)?;
    assert_eq!(undo.base_version_id(), edited.id());
    assert_eq!(undo.target_version_id(), initial.id());
    assert_eq!(undo.change_set().base_version_id(), edited.id());
    assert_eq!(undo.change_set().next_version_id(), initial.id());
    assert!(undo.change_set().changes().iter().any(|change| {
        matches!(
            change,
            Change::CalculatedCellChanged {
                address,
                previous: Some(ScalarValue::Text(previous)),
                next: None,
            } if *address == dependent && previous == "edited"
        )
    }));
    let undone = engine.publish_restoration(undo)?;

    assert_eq!(undone.version().id(), initial.id());
    assert_eq!(undone.version().runtime_id(), initial.runtime_id());
    assert_eq!(undone.version().canonical(), initial.canonical());
    assert_eq!(undone.version().calculation(), initial.calculation());
    assert_eq!(
        undone.version().calculation().epoch().id(),
        EpochId::new(1)?
    );
    assert_eq!(undone.version().canonical().cell(target), None);
    assert_eq!(undone.version().precedents(dependent), &[]);
    assert_eq!(undone.version().dependents(target), &[]);

    let redo = engine.prepare_restoration(&edited)?;
    assert!(redo.change_set().changes().iter().any(|change| {
        matches!(
            change,
            Change::CalculatedCellChanged {
                address,
                previous: None,
                next: Some(ScalarValue::Text(next)),
            } if *address == dependent && next == "edited"
        )
    }));
    let redone = engine.publish_restoration(redo)?;

    assert_eq!(redone.version().id(), edited.id());
    assert_eq!(redone.version().canonical(), edited.canonical());
    assert_eq!(redone.version().calculation(), edited.calculation());
    assert_eq!(
        redone.version().calculation().epoch().id(),
        EpochId::new(2)?
    );
    assert_eq!(redone.version().precedents(dependent), &[target]);
    assert_eq!(redone.version().dependents(target), &[dependent]);
    assert_eq!(
        redone.version().calculation().cell_value(target),
        Some(&ScalarValue::Text("edited".to_owned()))
    );
    assert_eq!(
        redone.version().calculation().cell_value(dependent),
        Some(&ScalarValue::Text("edited".to_owned()))
    );
    Ok(())
}

#[test]
fn runtime_revision_rejects_aba_stale_work_after_undo_and_redo() -> Result<(), Box<dyn Error>> {
    let mut engine = engine(10)?;
    let initial = engine.current_version();
    let edited = publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: address(0, 0)?,
            value: ScalarValue::Boolean(true),
        },
        2,
    )?
    .version()
    .clone();
    let stale_base_revision = engine.runtime_revision();
    let stale = engine.prepare_command(
        WorkbookCommand::SetCellLiteral {
            address: address(0, 1)?,
            value: ScalarValue::Boolean(false),
        },
        epoch(3)?,
    )?;

    let undo = engine.prepare_restoration(&initial)?;
    engine.publish_restoration(undo)?;
    let redo = engine.prepare_restoration(&edited)?;
    engine.publish_restoration(redo)?;
    let current_revision = engine.runtime_revision();

    assert_eq!(engine.current_version().id(), edited.id());
    assert_ne!(current_revision, stale_base_revision);
    assert_eq!(
        engine.publish(stale).err(),
        Some(PublishError::StaleBase {
            current_version: edited.id(),
            prepared_base_version: edited.id(),
            current_revision,
            prepared_base_revision: stale_base_revision,
        })
    );
    assert_eq!(engine.current_version().id(), edited.id());
    assert_eq!(engine.runtime_revision(), current_revision);
    Ok(())
}

#[test]
fn restoration_preserves_version_sheet_and_name_allocator_high_water_marks()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine(10)?;
    let initial = engine.current_version();
    let first = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::AddSheet {
                    name: SheetName::from_normalized("first-added")?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("first_name")?,
                    scope: DefinedNameScope::Workbook,
                    target: address(0, 0)?,
                },
            ],
        },
        2,
    )?;
    assert_eq!(first.version().id(), WorkbookVersionId::new(2)?);
    assert_eq!(
        first.command_result(),
        &CommandResult::Batch(vec![
            CommandResult::SheetAdded {
                sheet_id: SheetId::new(2)?,
            },
            CommandResult::NameDefined {
                name_id: msheet_next_semantics::DefinedNameId::new(1)?,
            },
        ])
    );

    let undo = engine.prepare_restoration(&initial)?;
    engine.publish_restoration(undo)?;
    let branched = publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::AddSheet {
                    name: SheetName::from_normalized("branch-added")?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("branch_name")?,
                    scope: DefinedNameScope::Workbook,
                    target: address(0, 0)?,
                },
            ],
        },
        3,
    )?;

    assert_eq!(branched.version().id(), WorkbookVersionId::new(3)?);
    assert_eq!(
        branched.command_result(),
        &CommandResult::Batch(vec![
            CommandResult::SheetAdded {
                sheet_id: SheetId::new(3)?,
            },
            CommandResult::NameDefined {
                name_id: msheet_next_semantics::DefinedNameId::new(2)?,
            },
        ])
    );
    Ok(())
}

#[test]
fn foreign_versions_and_restoration_capabilities_are_rejected() -> Result<(), Box<dyn Error>> {
    let first = engine(10)?;
    let mut second = engine(20)?;
    let foreign = first.current_version();
    let second_before = second.current_version();
    let second_revision = second.runtime_revision();

    assert_eq!(
        second.prepare_restoration(&foreign).err(),
        Some(RestorationError::ForeignRuntime {
            expected: RuntimeId::new(20)?,
            actual: RuntimeId::new(10)?,
        })
    );
    assert_eq!(second.current_version().id(), second_before.id());
    assert_eq!(second.runtime_revision(), second_revision);

    let prepared_by_first = first.prepare_restoration(&foreign)?;
    assert_eq!(
        second.publish_restoration(prepared_by_first).err(),
        Some(PublishError::ForeignRuntime {
            expected: RuntimeId::new(20)?,
            actual: RuntimeId::new(10)?,
        })
    );
    assert_eq!(second.current_version().id(), second_before.id());
    assert_eq!(second.runtime_revision(), second_revision);
    Ok(())
}

#[test]
fn reused_runtime_id_does_not_transfer_versions_or_restorations() -> Result<(), Box<dyn Error>> {
    let first = engine(10)?;
    let mut second = engine(10)?;
    let foreign = first.current_version();
    let second_before = second.current_version();
    let second_revision = second.runtime_revision();

    assert_eq!(
        second.prepare_restoration(&foreign).err(),
        Some(RestorationError::ForeignRuntime {
            expected: RuntimeId::new(10)?,
            actual: RuntimeId::new(10)?,
        })
    );
    assert_eq!(second.current_version().id(), second_before.id());
    assert_eq!(second.runtime_revision(), second_revision);

    let prepared_by_first = first.prepare_restoration(&foreign)?;
    assert_eq!(
        second.publish_restoration(prepared_by_first).err(),
        Some(PublishError::ForeignRuntime {
            expected: RuntimeId::new(10)?,
            actual: RuntimeId::new(10)?,
        })
    );
    assert_eq!(second.current_version().id(), second_before.id());
    assert_eq!(second.runtime_revision(), second_revision);
    Ok(())
}

#[test]
fn stale_restoration_fails_without_observable_effects() -> Result<(), Box<dyn Error>> {
    let mut engine = engine(10)?;
    let initial = engine.current_version();
    let stale_restore = engine.prepare_restoration(&initial)?;
    let stale_base_revision = engine.runtime_revision();
    let current = publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: address(0, 0)?,
            value: ScalarValue::Boolean(true),
        },
        2,
    )?
    .version()
    .clone();
    let current_revision = engine.runtime_revision();

    assert_eq!(
        engine.publish_restoration(stale_restore).err(),
        Some(PublishError::StaleBase {
            current_version: current.id(),
            prepared_base_version: initial.id(),
            current_revision,
            prepared_base_revision: stale_base_revision,
        })
    );
    assert_eq!(engine.current_version().id(), current.id());
    assert_eq!(engine.current_version().canonical(), current.canonical());
    assert_eq!(
        engine.current_version().calculation(),
        current.calculation()
    );
    assert_eq!(engine.runtime_revision(), current_revision);
    Ok(())
}
