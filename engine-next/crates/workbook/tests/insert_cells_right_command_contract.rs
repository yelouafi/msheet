//! Black-box contracts for bounded rightward cell insertion.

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
        RuntimeId::new(47)?,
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

fn insert_cells_right(sheet_id: SheetId, start_column: u32) -> WorkbookCommand {
    WorkbookCommand::InsertCellsRight {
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
    reason = "the focused publication keeps bounded-lane movement and participant assertions together"
)]
fn insertion_moves_only_lane_cells_and_transforms_all_reference_owners()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("other")?,
        },
        2,
    )?;
    let source = address(1, 0, 0)?;
    let moved_formula = address(1, 0, 1)?;
    let fixed_cell = address(1, 1, 0)?;
    let outside_formula = address(1, 2, 0)?;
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
                    address: moved_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Relative(0),
                        AxisReference::Relative(-1),
                    )?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: fixed_cell,
                    value: ScalarValue::Text("fixed".to_owned()),
                },
                WorkbookCommand::SetCellFormula {
                    address: outside_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(0),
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

    let publication = publish(&mut engine, insert_cells_right(SheetId::new(1)?, 0), 4)?;

    assert_eq!(
        publication.command_result(),
        &CommandResult::CellsInsertedRight {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            row_count: NonZeroU32::MIN,
            start_column: 0,
            count: NonZeroU32::MIN,
        }
    );
    let version = publication.version();
    let moved_source = address(1, 0, 1)?;
    let moved_formula = address(1, 0, 2)?;
    assert_eq!(version.canonical().cell(source), None);
    assert_eq!(
        version
            .canonical()
            .cell(fixed_cell)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("fixed".to_owned()))
    );
    assert_eq!(
        version.calculation().cell_value(moved_formula),
        Some(&number(10.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(outside_formula),
        Some(&number(10.0)?)
    );
    assert_eq!(
        version.calculation().cell_value(cross_sheet_formula),
        Some(&number(10.0)?)
    );
    assert_eq!(version.precedents(moved_formula), &[moved_source]);
    assert_eq!(version.precedents(outside_formula), &[moved_source]);
    assert_eq!(version.precedents(cross_sheet_formula), &[moved_source]);
    assert_eq!(
        version.canonical().defined_names()[0].target(),
        DefinedNameTarget::Cell(moved_source)
    );
    assert_eq!(
        version.canonical().formula_text(moved_formula),
        Some(String::from("=R[0]C[-1]"))
    );
    assert_eq!(
        version.canonical().formula_text(outside_formula),
        Some(String::from("=R1C2"))
    );

    let restoration = engine.prepare_restoration(&before)?;
    let restored = engine.publish_restoration(restoration)?;
    assert_eq!(restored.version().canonical(), before.canonical());
    assert_eq!(restored.version().calculation(), before.calculation());
    Ok(())
}

#[test]
fn ordered_batch_commands_use_the_post_insertion_lane_space() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let insertion_slot = address(1, 0, 1)?;
    let shifted = address(1, 0, 2)?;

    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: insertion_slot,
                    value: ScalarValue::Text("before".to_owned()),
                },
                insert_cells_right(SheetId::new(1)?, 1),
                WorkbookCommand::SetCellLiteral {
                    address: insertion_slot,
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
            .cell(insertion_slot)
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
fn unknown_sheet_and_lane_overflow_leave_the_published_version_unchanged()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let last = address(1, 0, u32::MAX)?;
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
        preparation_error(
            engine.prepare_command(insert_cells_right(SheetId::new(99)?, 0), epoch(3)?,)
        )?,
        PrepareError::UnknownSheet(SheetId::new(99)?)
    );
    assert_eq!(
        preparation_error(
            engine.prepare_command(insert_cells_right(SheetId::new(1)?, 0), epoch(3)?,)
        )?,
        PrepareError::StructuralEditCoordinateOverflow(last)
    );
    assert_eq!(engine.current_version().id(), before.id());
    assert_eq!(engine.current_version().canonical(), before.canonical());
    assert_eq!(engine.current_version().calculation(), before.calculation());
    Ok(())
}
