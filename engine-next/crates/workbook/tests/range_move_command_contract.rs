//! Black-box contracts for rectangular range moves.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaIrVersion, FormulaLookupName, FormulaNameReference, FormulaNode,
    FormulaNodeId, FormulaNodeKind, FormulaReference, ParsedCellReference, ParsedFormula,
    ParsedNameReference, ParsedReference, ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetError, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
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
        RuntimeId::new(57)?,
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

fn range(
    sheet: u128,
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        SheetId::new(sheet)?,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )?)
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

fn publish(
    engine: &mut WorkbookEngine,
    command: WorkbookCommand,
    token: u128,
) -> Result<msheet_next_workbook::Publication, Box<dyn Error>> {
    let prepared = engine.prepare_command(command, epoch(token)?)?;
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
    reason = "one overlap publication keeps the before-state transfer and participant assertions together"
)]
fn overlapping_move_uses_before_state_and_updates_source_and_destination_dependents()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let source_a = address(1, 0, 0)?;
    let source_b = address(1, 1, 0)?;
    let source_c = address(1, 1, 1)?;
    let overwritten = address(1, 0, 2)?;
    let following_formula = address(1, 3, 0)?;
    let fixed_formula = address(1, 3, 1)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source_a,
                    value: ScalarValue::Text("a".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: source_b,
                    value: ScalarValue::Text("b".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: source_c,
                    value: ScalarValue::Text("c".to_owned()),
                },
                WorkbookCommand::SetCellLiteral {
                    address: overwritten,
                    value: ScalarValue::Text("overwritten".to_owned()),
                },
                WorkbookCommand::SetCellFormula {
                    address: following_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(1),
                        AxisReference::Absolute(1),
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: fixed_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(2),
                    )?,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("source")?,
                    scope: DefinedNameScope::Workbook,
                    target: source_c,
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("destination")?,
                    scope: DefinedNameScope::Workbook,
                    target: overwritten,
                },
            ],
        },
        2,
    )?;
    let before = engine.current_version();
    let source = range(1, 0, 0, 2, 2)?;
    let target_start = address(1, 0, 1)?;

    let publication = publish(
        &mut engine,
        WorkbookCommand::MoveRange {
            source,
            target_start,
        },
        3,
    )?;
    assert_eq!(
        publication.command_result(),
        &CommandResult::RangeMoved {
            source,
            target: range(1, 0, 1, 2, 3)?,
        }
    );
    let version = publication.version();
    assert_eq!(version.canonical().cell(source_a), None);
    assert_eq!(version.canonical().cell(source_b), None);
    assert_eq!(
        version
            .canonical()
            .cell(address(1, 0, 1)?)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("a".to_owned()))
    );
    assert_eq!(version.canonical().cell(overwritten), None);
    assert_eq!(
        version
            .canonical()
            .cell(address(1, 1, 1)?)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("b".to_owned()))
    );
    assert_eq!(
        version
            .canonical()
            .cell(address(1, 1, 2)?)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("c".to_owned()))
    );
    assert_eq!(version.precedents(following_formula), &[address(1, 1, 2)?]);
    assert!(version.precedents(fixed_formula).is_empty());
    assert_eq!(
        version.calculation().cell_value(fixed_formula),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        version.canonical().defined_names()[0].target(),
        DefinedNameTarget::Cell(address(1, 1, 2)?)
    );
    assert_eq!(
        version.canonical().defined_names()[1].target(),
        DefinedNameTarget::DeletedCell
    );

    let restored = engine.publish_restoration(engine.prepare_restoration(&before)?)?;
    assert_eq!(restored.version().canonical(), before.canonical());
    assert_eq!(restored.version().calculation(), before.calculation());
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one cross-sheet publication keeps cell and contextual-name meaning assertions together"
)]
fn cross_sheet_move_preserves_old_local_formula_and_contextual_name_meaning()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    publish(
        &mut engine,
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("other")?,
        },
        2,
    )?;
    let old_local = address(1, 0, 0)?;
    let cell_formula = address(1, 1, 1)?;
    let name_formula = address(1, 1, 2)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: old_local,
                    value: ScalarValue::Text("old-local".to_owned()),
                },
                WorkbookCommand::DefineName {
                    name: DefinedNameName::from_normalized("rate")?,
                    scope: DefinedNameScope::Worksheet(SheetId::new(1)?),
                    target: old_local,
                },
                WorkbookCommand::SetCellFormula {
                    address: cell_formula,
                    formula: reference_formula(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(0),
                    )?,
                },
                WorkbookCommand::SetCellFormula {
                    address: name_formula,
                    formula: contextual_name("rate")?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 4, 5)?,
                    value: ScalarValue::Text("destination".to_owned()),
                },
            ],
        },
        3,
    )?;
    let name_id = engine.current_version().canonical().defined_names()[0].id();

    publish(
        &mut engine,
        WorkbookCommand::MoveRange {
            source: range(1, 1, 1, 2, 3)?,
            target_start: address(2, 4, 5)?,
        },
        4,
    )?;
    let version = engine.current_version();
    let moved_cell_formula = address(2, 4, 5)?;
    let moved_name_formula = address(2, 4, 6)?;
    for moved_formula in [moved_cell_formula, moved_name_formula] {
        assert_eq!(
            version.calculation().cell_value(moved_formula),
            Some(&ScalarValue::Text("old-local".to_owned()))
        );
        assert_eq!(version.precedents(moved_formula), &[old_local]);
    }
    assert_eq!(version.canonical().cell(cell_formula), None);
    assert_eq!(version.canonical().cell(name_formula), None);
    assert_eq!(
        version
            .canonical()
            .formula_text(moved_cell_formula)
            .as_deref(),
        Some("='sheet1'!R1C1")
    );
    let formula = version
        .canonical()
        .cell(moved_name_formula)
        .and_then(|content| content.as_formula())
        .ok_or("moved name formula exists")?;
    assert!(matches!(
        formula.root().kind(),
        FormulaNodeKind::Reference(FormulaReference::Name(FormulaNameReference::Explicit(id)))
            if *id == name_id
    ));
    assert_eq!(
        version.canonical().defined_names()[0].scope(),
        DefinedNameScope::Worksheet(SheetId::new(1)?)
    );
    Ok(())
}

#[test]
fn later_batch_commands_observe_post_move_coordinates() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let source_address = address(1, 0, 0)?;
    let target_address = address(1, 2, 2)?;
    publish(
        &mut engine,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: source_address,
                    value: ScalarValue::Text("source".to_owned()),
                },
                WorkbookCommand::MoveRange {
                    source: range(1, 0, 0, 1, 1)?,
                    target_start: target_address,
                },
                WorkbookCommand::SetCellLiteral {
                    address: target_address,
                    value: ScalarValue::Text("replacement".to_owned()),
                },
            ],
        },
        2,
    )?;

    let version = engine.current_version();
    assert_eq!(version.canonical().cell(source_address), None);
    assert_eq!(
        version
            .canonical()
            .cell(target_address)
            .and_then(|cell| cell.as_literal()),
        Some(&ScalarValue::Text("replacement".to_owned()))
    );
    Ok(())
}

#[test]
fn invalid_sheets_and_target_overflow_reject_atomically() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    let before = engine.current_version();
    let unknown = SheetId::new(99)?;
    let unknown_source = CellRange::new(
        unknown,
        CellCoordinate::new(0, 0),
        CellCoordinate::new(1, 1),
    )?;
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::MoveRange {
                source: unknown_source,
                target_start: address(1, 0, 0)?,
            },
            epoch(2)?,
        ))?,
        PrepareError::UnknownSheet(unknown)
    );
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::MoveRange {
                source: range(1, 0, 0, 1, 1)?,
                target_start: CellAddress::new(unknown, CellCoordinate::new(0, 0)),
            },
            epoch(2)?,
        ))?,
        PrepareError::UnknownSheet(unknown)
    );

    let overflow_target = address(1, u32::MAX, 0)?;
    assert_eq!(
        preparation_error(engine.prepare_command(
            WorkbookCommand::MoveRange {
                source: range(1, 0, 0, 1, 1)?,
                target_start: overflow_target,
            },
            epoch(2)?,
        ))?,
        PrepareError::StructuralEditCoordinateOverflow(overflow_target)
    );
    assert_eq!(engine.current_version().id(), before.id());
    assert_eq!(engine.current_version().canonical(), before.canonical());
    Ok(())
}
