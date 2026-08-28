//! Black-box contracts for the first Phase 2 structural-command vertical.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedCellReference, ParsedFormula, ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetNumber,
    TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CommandResult, DefinedNameName, DefinedNameScope, DefinedNameTarget,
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
        RuntimeId::new(40)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings()?,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn address(sheet: u128, row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(row, column),
    ))
}

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn reference_formula(
    sheet: ParsedSheetReference,
    row: AxisReference,
    column: AxisReference,
) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                sheet, row, column,
            ))),
        ),
    )?)
}

fn insert_row(sheet_id: SheetId, start_row: u32) -> WorkbookCommand {
    WorkbookCommand::InsertRows {
        sheet_id,
        start_row,
        count: NonZeroU32::MIN,
    }
}

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    epoch_token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let prepared = engine.prepare_command(command, epoch(epoch_token)?)?;
    Ok(engine.publish(prepared)?)
}

fn preparation_error(
    result: Result<msheet_next_workbook::PreparedTransaction, PrepareError>,
) -> Result<PrepareError, Box<dyn Error>> {
    match result {
        Ok(_) => Err("command unexpectedly prepared successfully".into()),
        Err(error) => Ok(error),
    }
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "the focused end-to-end contract keeps one structural publication and all participant assertions together"
)]
fn insertion_moves_cells_names_and_formula_targets_from_one_before_state()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let added = publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("other")?,
        },
        2,
    )?;
    assert_eq!(
        added.command_result(),
        &CommandResult::SheetAdded {
            sheet_id: SheetId::new(2)?,
        }
    );
    let source = address(1, 0, 0)?;
    let local_formula = address(1, 1, 0)?;
    let cross_sheet_formula = address(2, 0, 0)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source,
                    value: number(10.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: local_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Relative(-1),
                        AxisReference::Relative(0),
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: cross_sheet_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Named(FormulaLookupName::from_normalized("sheet1")?),
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(0),
                    )?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("source")?,
                    scope: DefinedNameScope::Workbook,
                    target: source,
                },
            ],
        },
        3,
    )?;
    let before = engine.current_version();

    let publication = publish(&mut engine, insert_row(SheetId::new(1)?, 0), 4)?;

    assert_eq!(
        publication.command_result(),
        &CommandResult::RowsInserted {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            count: NonZeroU32::MIN,
        }
    );
    let version = publication.version();
    let moved_source = address(1, 1, 0)?;
    let moved_local_formula = address(1, 2, 0)?;
    assert_eq!(version.canonical().cell(source), None);
    assert_eq!(
        version
            .canonical()
            .cell(moved_source)
            .and_then(|cell| cell.as_literal()),
        Some(&number(10.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(moved_local_formula),
        Some(&number(10.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(cross_sheet_formula),
        Some(&number(10.0)?)
    );
    assert_eq!(version.precedents(moved_local_formula), &[moved_source]);
    assert_eq!(version.precedents(cross_sheet_formula), &[moved_source]);
    assert_eq!(
        version.canonical().defined_names()[0].target(),
        DefinedNameTarget::Cell(moved_source)
    );
    assert_eq!(
        version.canonical().formula_text(moved_local_formula),
        Some(String::from("=R[-1]C[0]"))
    );
    assert_eq!(
        version.canonical().formula_text(cross_sheet_formula),
        Some(String::from("='sheet1'!R2C1"))
    );

    assert_eq!(
        before
            .canonical()
            .cell(source)
            .and_then(|cell| cell.as_literal()),
        Some(&number(10.0)?)
    );
    assert_eq!(
        before.canonical().defined_names()[0].target(),
        DefinedNameTarget::Cell(source)
    );

    let restoration = engine.prepare_restoration(&before)?;
    let restored = engine.publish_restoration(restoration)?;
    assert_eq!(restored.version().canonical(), before.canonical());
    assert_eq!(restored.version().calculation(), before.calculation());
    Ok(())
}

#[test]
fn ordered_batch_commands_after_insertion_use_the_new_coordinate_space()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let row = address(1, 1, 0)?;
    let shifted = address(1, 2, 0)?;

    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: row,
                    value: ScalarValue::Text("before".to_owned()),
                },
                insert_row(SheetId::new(1)?, 1),
                WorkbookCommand::SetCellLiteral {
                    address: row,
                    value: ScalarValue::Text("inserted".to_owned()),
                },
            ],
        },
        2,
    )?;

    let version = engine.current_version();
    assert_eq!(
        version
            .canonical()
            .cell(row)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("inserted".to_owned()))
    );
    assert_eq!(
        version
            .canonical()
            .cell(shifted)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("before".to_owned()))
    );
    Ok(())
}

#[test]
fn unknown_sheet_and_coordinate_overflow_leave_the_published_version_unchanged()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let last = address(1, u32::MAX, 0)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellLiteral {
            address: last,
            value: ScalarValue::Boolean(true),
        },
        2,
    )?;
    let before = engine.current_version();

    assert_eq!(
        preparation_error(engine.prepare_command(insert_row(SheetId::new(99)?, 0), epoch(3)?,))?,
        PrepareError::UnknownSheet(SheetId::new(99)?)
    );
    assert_eq!(
        preparation_error(engine.prepare_command(insert_row(SheetId::new(1)?, 0), epoch(3)?,))?,
        PrepareError::StructuralEditCoordinateOverflow(last)
    );
    let after = engine.current_version();
    assert_eq!(after.id(), before.id());
    assert_eq!(after.canonical(), before.canonical());
    assert_eq!(after.calculation(), before.calculation());
    Ok(())
}

#[test]
fn unrepresentable_transformed_relative_reference_fails_atomically() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("other")?,
        },
        2,
    )?;
    let formula_address = address(2, 0, 0)?;
    publish(
        &mut engine,
        WorkbookCommand::SetCellFormula {
            address: formula_address,
            formula: reference_formula(
                ParsedSheetReference::Named(FormulaLookupName::from_normalized("sheet1")?),
                AxisReference::Relative(i32::MAX),
                AxisReference::Absolute(0),
            )?,
        },
        3,
    )?;
    let before = engine.current_version();

    let error =
        preparation_error(engine.prepare_command(insert_row(SheetId::new(1)?, 0), epoch(4)?))?;

    assert_eq!(
        error,
        PrepareError::StructuralFormulaReferenceOverflow { formula_address }
    );
    assert_eq!(engine.current_version().id(), before.id());
    assert_eq!(engine.current_version().canonical(), before.canonical());
    assert_eq!(engine.current_version().calculation(), before.calculation());
    Ok(())
}
