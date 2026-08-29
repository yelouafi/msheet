//! Black-box contracts for bounded leftward cell deletion.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, FormulaReference, ParsedCellReference, ParsedFormula, ParsedNameReference,
    ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, Change, CommandResult, DefinedNameName, DefinedNameScope, DefinedNameTarget,
    PrepareError, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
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
        RuntimeId::new(52)?,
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

fn direct_reference(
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

fn contextual_name(name: &str) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Name(ParsedNameReference::Contextual(
                FormulaLookupName::from_normalized(name)?,
            ))),
        ),
    )?)
}

fn delete_cells_left(sheet_id: SheetId, start_column: u32) -> WorkbookCommand {
    WorkbookCommand::DeleteCellsLeft {
        sheet_id,
        start_row: 0,
        row_count: NonZeroU32::MIN,
        start_column,
        count: NonZeroU32::MIN,
    }
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let prepared = engine.prepare_command(command, epoch(token)?)?;
    Ok(engine.publish(prepared)?)
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one bounded deletion publication keeps lane, tombstone, name, and restoration assertions together"
)]
fn deletion_marks_targets_without_moving_cells_outside_the_lane() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let source = address(0, 2)?;
    let survivor = address(0, 4)?;
    let fixed = address(1, 4)?;
    let direct_formula = address(0, 5)?;
    let outside_formula = address(2, 0)?;
    let name_formula = address(2, 6)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source,
                    value: ScalarValue::Text("source".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: survivor,
                    value: ScalarValue::Text("survivor".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: fixed,
                    value: ScalarValue::Text("fixed".to_owned()),
                },
                WorkbookCommand::SetCellFormula {
                    address: direct_formula,
                    formula: direct_reference(
                        AxisReference::Relative(0),
                        AxisReference::Relative(-3),
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: outside_formula,
                    formula: direct_reference(
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(2),
                    )?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("source_name")?,
                    scope: DefinedNameScope::Workbook,
                    target: source,
                },
                WorkbookCommand::SetCellFormula {
                    address: name_formula,
                    formula: contextual_name("source_name")?,
                },
            ],
        },
        2,
    )?;
    let before = engine.current_version();

    let publication = publish(&mut engine, delete_cells_left(SheetId::new(1)?, 2), 3)?;
    assert_eq!(
        publication.command_result(),
        &CommandResult::CellsDeletedLeft {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            row_count: NonZeroU32::MIN,
            start_column: 2,
            count: NonZeroU32::MIN,
        }
    );
    assert!(publication.change_set().changes().iter().any(|change| {
        matches!(
            change,
            Change::DefinedNameTargetChanged {
                previous: DefinedNameTarget::Cell(previous),
                next: DefinedNameTarget::DeletedCell,
                ..
            } if *previous == source
        )
    }));

    let version = publication.version();
    let moved_survivor = address(0, 3)?;
    let moved_direct_formula = address(0, 4)?;
    assert_eq!(version.canonical().cell(source), None);
    assert_eq!(
        version
            .canonical()
            .cell(moved_survivor)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("survivor".to_owned()))
    );
    assert_eq!(
        version
            .canonical()
            .cell(fixed)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("fixed".to_owned()))
    );
    for formula_address in [moved_direct_formula, outside_formula, name_formula] {
        assert_eq!(
            version.calculation().cell_value(formula_address),
            Some(&ScalarValue::Error(SpreadsheetError::Reference))
        );
        assert!(version.precedents(formula_address).is_empty());
    }
    assert_eq!(
        version
            .canonical()
            .formula_text(moved_direct_formula)
            .as_deref(),
        Some("=#REF!")
    );
    let formula = version
        .canonical()
        .cell(moved_direct_formula)
        .and_then(|content| content.as_formula())
        .ok_or("direct formula survives")?;
    assert!(matches!(
        formula.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::DeletedCell)
    ));
    assert_eq!(
        version.canonical().defined_names()[0].target(),
        DefinedNameTarget::DeletedCell
    );

    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: source,
            value: ScalarValue::Text("replacement".to_owned()),
        },
        4,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(moved_direct_formula),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );

    let restoration = engine.prepare_restoration(&before)?;
    let restored = engine.publish_restoration(restoration)?;
    assert_eq!(restored.version().canonical(), before.canonical());
    assert_eq!(restored.version().calculation(), before.calculation());
    Ok(())
}

#[test]
fn later_batch_commands_use_post_deletion_coordinates() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: address(0, 1)?,
                    value: ScalarValue::Text("shifted".to_owned()),
                },
                delete_cells_left(SheetId::new(1)?, 0),
                WorkbookCommand::SetCellLiteral {
                    address: address(0, 0)?,
                    value: ScalarValue::Text("replacement".to_owned()),
                },
            ],
        },
        2,
    )?;

    assert_eq!(
        engine
            .current_version()
            .canonical()
            .cell(address(0, 0)?)
            .and_then(|content| content.as_literal()),
        Some(&ScalarValue::Text("replacement".to_owned()))
    );
    Ok(())
}

#[test]
fn unknown_sheet_rejects_deletion_without_publication() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let before = engine.current_version();

    let result = engine.prepare_command(delete_cells_left(SheetId::new(99)?, 0), epoch(2)?);
    assert_eq!(
        result.err(),
        Some(PrepareError::UnknownSheet(SheetId::new(99)?))
    );
    assert_eq!(engine.current_version().id(), before.id());
    Ok(())
}
