//! Black-box contracts for table-header synchronization and metadata removal.

use std::error::Error;

use msheet_next_formula::{
    FormulaFunctionId, FormulaIrVersion, FormulaLookupName, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedFormula,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetNumber,
    TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CommandResult, PrepareError, SheetName, TableColumnName, TableName,
    WorkbookCommand, WorkbookEngine, Worksheet,
};

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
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

fn scalar_formula() -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::RAND,
                arguments: Vec::new(),
            },
        ),
    )?)
}

fn header_text(engine: &WorkbookEngine, address: CellAddress) -> Option<ScalarValue> {
    engine
        .current_version()
        .canonical()
        .cell(address)
        .and_then(msheet_next_workbook::CellContent::as_literal)
        .cloned()
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one lifecycle contract keeps every header representation and retained version directly comparable"
)]
fn table_headers_are_one_atomic_literal_and_metadata_invariant() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let initial = engine.current_version().clone();
    let created = engine.publish(engine.prepare_command(
        WorkbookCommand::CreateTable {
            name: TableName::new("Sales", lookup("sales")?)?,
            range: msheet_next_semantics::CellRange::new(
                SheetId::new(1)?,
                CellCoordinate::new(0, 0),
                CellCoordinate::new(3, 2),
            )?,
            columns: vec![
                TableColumnName::new("Item", lookup("item")?)?,
                TableColumnName::new("Amount", lookup("amount")?)?,
            ],
        },
        epoch(2)?,
    )?)?;
    let CommandResult::TableCreated {
        table_id,
        column_ids,
    } = created.command_result()
    else {
        return Err("table creation must return identities".into());
    };
    let amount_id = *column_ids.get(1).ok_or("amount identity must exist")?;
    assert_eq!(
        header_text(&engine, address(0, 0)?),
        Some(ScalarValue::Text("Item".to_owned()))
    );
    assert_eq!(
        header_text(&engine, address(0, 1)?),
        Some(ScalarValue::Text("Amount".to_owned()))
    );
    assert!(initial.canonical().cell(address(0, 0)?).is_none());
    assert!(initial.canonical().cell(address(0, 1)?).is_none());

    engine.publish(engine.prepare_command(
        WorkbookCommand::SetCellLiteral {
            address: address(0, 1)?,
            value: ScalarValue::Text("Item".to_owned()),
        },
        epoch(3)?,
    )?)?;
    assert_eq!(
        header_text(&engine, address(0, 1)?),
        Some(ScalarValue::Text("Item2".to_owned()))
    );
    assert_eq!(
        engine
            .current_version()
            .canonical()
            .table(*table_id)
            .and_then(|table| {
                table
                    .column(amount_id)
                    .map(|column| column.name().display())
            }),
        Some("Item2")
    );

    let cleared = engine.publish(engine.prepare_command(
        WorkbookCommand::ClearCell {
            address: address(0, 1)?,
        },
        epoch(4)?,
    )?)?;
    assert_eq!(
        cleared.command_result(),
        &CommandResult::CellLiteralSet {
            address: address(0, 1)?,
        }
    );
    assert_eq!(
        header_text(&engine, address(0, 1)?),
        Some(ScalarValue::Text("Column1".to_owned()))
    );

    engine.publish(engine.prepare_command(
        WorkbookCommand::SetCellLiteral {
            address: address(0, 1)?,
            value: number(123.0)?,
        },
        epoch(5)?,
    )?)?;
    assert_eq!(
        header_text(&engine, address(0, 1)?),
        Some(ScalarValue::Text("123".to_owned()))
    );

    engine.publish(engine.prepare_command(
        WorkbookCommand::RenameTableColumn {
            table_id: *table_id,
            column_id: amount_id,
            name: TableColumnName::new("Gross", lookup("gross")?)?,
        },
        epoch(6)?,
    )?)?;
    assert_eq!(
        header_text(&engine, address(0, 1)?),
        Some(ScalarValue::Text("Gross".to_owned()))
    );

    let before_failure = engine.current_version().clone();
    let error = engine
        .prepare_command(
            WorkbookCommand::Batch {
                commands: vec![
                    WorkbookCommand::SetCellLiteral {
                        address: address(0, 1)?,
                        value: ScalarValue::Text("Changed".to_owned()),
                    },
                    WorkbookCommand::SetCellFormula {
                        address: address(0, 1)?,
                        formula: scalar_formula()?,
                    },
                ],
            },
            epoch(7)?,
        )
        .err();
    assert_eq!(
        error,
        Some(PrepareError::FormulaInTableHeader {
            table_id: *table_id,
            column_id: amount_id,
        })
    );
    assert_eq!(engine.current_version().id(), before_failure.id());
    assert_eq!(
        engine.current_version().canonical(),
        before_failure.canonical()
    );
    assert_eq!(
        header_text(&engine, address(0, 1)?),
        Some(ScalarValue::Text("Gross".to_owned()))
    );
    Ok(())
}
