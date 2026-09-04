//! Black-box contracts for ordinary range transfer through table data cells.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaLookupName,
    FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedCellReference, ParsedFormula,
    ParsedReference, ParsedSheetReference, ParsedStructuredReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CellContent, CommandResult, PrepareError, SheetName, TableColumnName,
    TableName, WorkbookCommand, WorkbookEngine, Worksheet,
};

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn range(
    start_row: u32,
    start_column: u32,
    end_row: u32,
    end_column: u32,
) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(start_row, start_column),
        CellCoordinate::new(end_row, end_column),
    )?)
}

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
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
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(114)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn lookup(value: &str) -> Result<FormulaLookupName, Box<dyn Error>> {
    Ok(FormulaLookupName::from_normalized(value)?)
}

fn sum_amount() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::SUM,
                arguments: vec![FormulaArgument::Expression(Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Reference(ParsedReference::Structured(
                        ParsedStructuredReference::column(lookup("sales")?, lookup("amount")?),
                    )),
                )))],
            },
        ),
    )?)
}

fn direct_formula(row: u32, column: u32) -> Result<ParsedFormula, Box<dyn Error>> {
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

fn create_table() -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::CreateTable {
        name: TableName::from_normalized("sales")?,
        range: range(0, 0, 4, 2)?,
        columns: vec![
            TableColumnName::from_normalized("item")?,
            TableColumnName::from_normalized("amount")?,
        ],
    })
}

fn set_number(row: u32, column: u32, value: f64) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::SetCellLiteral {
        address: address(row, column)?,
        value: number(value)?,
    })
}

fn assert_number(
    engine: &WorkbookEngine,
    row: u32,
    column: u32,
    expected: f64,
) -> Result<(), Box<dyn Error>> {
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(address(row, column)?),
        Some(&number(expected)?)
    );
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one lifecycle mirrors the four witnessed copy/move directions and exact restoration"
)]
fn copy_and_move_to_or_from_data_cells_preserve_table_metadata() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let created = engine.publish(engine.prepare_command(create_table()?, epoch(2)?)?)?;
    let CommandResult::TableCreated { table_id, .. } = created.command_result() else {
        return Err("table creation must return an identity".into());
    };
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_number(1, 1, 10.0)?,
                set_number(2, 1, 20.0)?,
                set_number(3, 1, 30.0)?,
                set_number(1, 7, 70.0)?,
                set_number(2, 7, 80.0)?,
                WorkbookCommand::SetCellFormula {
                    address: address(0, 3)?,
                    formula: sum_amount()?,
                },
            ],
        },
        epoch(3)?,
    )?)?;
    let baseline = engine.current_version();
    let baseline_table = baseline
        .canonical()
        .table(*table_id)
        .ok_or("table must exist")?
        .clone();
    let table_values = range(1, 1, 3, 2)?;
    let outside_values = range(1, 7, 3, 8)?;

    engine.publish(engine.prepare_command(
        WorkbookCommand::CopyRange {
            source: table_values,
            target_start: address(1, 7)?,
            name_conflict_resolutions: Vec::new(),
        },
        epoch(4)?,
    )?)?;
    assert_number(&engine, 1, 7, 10.0)?;
    assert_number(&engine, 2, 7, 20.0)?;
    assert_number(&engine, 0, 3, 60.0)?;

    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_number(1, 7, 70.0)?,
                set_number(2, 7, 80.0)?,
                WorkbookCommand::CopyRange {
                    source: outside_values,
                    target_start: address(1, 1)?,
                    name_conflict_resolutions: Vec::new(),
                },
            ],
        },
        epoch(5)?,
    )?)?;
    assert_number(&engine, 1, 1, 70.0)?;
    assert_number(&engine, 2, 1, 80.0)?;
    assert_number(&engine, 0, 3, 180.0)?;

    engine.publish_restoration(engine.prepare_restoration(&baseline)?)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::MoveRange {
            source: table_values,
            target_start: address(1, 7)?,
        },
        epoch(6)?,
    )?)?;
    assert_eq!(
        engine.current_version().canonical().cell(address(1, 1)?),
        None
    );
    assert_eq!(
        engine.current_version().canonical().cell(address(2, 1)?),
        None
    );
    assert_number(&engine, 1, 7, 10.0)?;
    assert_number(&engine, 2, 7, 20.0)?;
    assert_number(&engine, 0, 3, 30.0)?;

    engine.publish_restoration(engine.prepare_restoration(&baseline)?)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::MoveRange {
            source: outside_values,
            target_start: address(1, 1)?,
        },
        epoch(7)?,
    )?)?;
    assert_eq!(
        engine.current_version().canonical().cell(address(1, 7)?),
        None
    );
    assert_eq!(
        engine.current_version().canonical().cell(address(2, 7)?),
        None
    );
    assert_number(&engine, 1, 1, 70.0)?;
    assert_number(&engine, 2, 1, 80.0)?;
    assert_number(&engine, 0, 3, 180.0)?;

    assert_eq!(
        engine
            .current_version()
            .canonical()
            .table(*table_id)
            .ok_or("table must remain")?,
        &baseline_table
    );
    assert_eq!(
        baseline
            .canonical()
            .table(*table_id)
            .ok_or("retained table must remain")?,
        &baseline_table
    );
    assert_eq!(
        baseline.calculation().cell_value(address(0, 3)?),
        Some(&number(60.0)?)
    );
    Ok(())
}

#[test]
fn formulas_transfer_through_data_cells_without_mutating_table_metadata()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let created = engine.publish(engine.prepare_command(create_table()?, epoch(2)?)?)?;
    let CommandResult::TableCreated { table_id, .. } = created.command_result() else {
        return Err("table creation must return an identity".into());
    };
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_number(1, 8, 42.0)?,
                WorkbookCommand::SetCellFormula {
                    address: address(1, 7)?,
                    formula: direct_formula(1, 8)?,
                },
            ],
        },
        epoch(3)?,
    )?)?;
    let baseline_table = engine
        .current_version()
        .canonical()
        .table(*table_id)
        .ok_or("table must exist")?
        .clone();

    engine.publish(engine.prepare_command(
        WorkbookCommand::CopyRange {
            source: range(1, 7, 2, 8)?,
            target_start: address(1, 1)?,
            name_conflict_resolutions: Vec::new(),
        },
        epoch(4)?,
    )?)?;
    assert!(matches!(
        engine.current_version().canonical().cell(address(1, 1)?),
        Some(CellContent::Formula { .. })
    ));
    assert_number(&engine, 1, 1, 42.0)?;

    engine.publish(engine.prepare_command(
        WorkbookCommand::MoveRange {
            source: range(1, 1, 2, 2)?,
            target_start: address(2, 7)?,
        },
        epoch(5)?,
    )?)?;
    assert_eq!(
        engine.current_version().canonical().cell(address(1, 1)?),
        None
    );
    assert!(matches!(
        engine.current_version().canonical().cell(address(2, 7)?),
        Some(CellContent::Formula { .. })
    ));
    assert_number(&engine, 2, 7, 42.0)?;
    assert_eq!(
        engine
            .current_version()
            .canonical()
            .table(*table_id)
            .ok_or("table must remain")?,
        &baseline_table
    );
    Ok(())
}

#[test]
fn headers_and_boundary_crossing_transfers_are_rejected_atomically() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let created = engine.publish(engine.prepare_command(create_table()?, epoch(2)?)?)?;
    let CommandResult::TableCreated { table_id, .. } = created.command_result() else {
        return Err("table creation must return an identity".into());
    };
    let before = engine.current_version();
    let rejected = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                set_number(8, 8, 99.0)?,
                WorkbookCommand::CopyRange {
                    source: range(0, 1, 1, 2)?,
                    target_start: address(8, 0)?,
                    name_conflict_resolutions: Vec::new(),
                },
            ],
        },
        epoch(3)?,
    );
    assert_eq!(
        rejected.err(),
        Some(PrepareError::StructuralEditTouchesTable {
            table_id: *table_id,
        })
    );
    assert_eq!(engine.current_version().canonical(), before.canonical());
    assert_eq!(engine.current_version().calculation(), before.calculation());

    for command in [
        WorkbookCommand::CopyRange {
            source: range(2, 1, 5, 2)?,
            target_start: address(8, 0)?,
            name_conflict_resolutions: Vec::new(),
        },
        WorkbookCommand::MoveRange {
            source: range(8, 0, 11, 1)?,
            target_start: address(2, 1)?,
        },
    ] {
        assert_eq!(
            engine.prepare_command(command, epoch(4)?).err(),
            Some(PrepareError::StructuralEditTouchesTable {
                table_id: *table_id,
            })
        );
    }
    Ok(())
}
