//! Black-box contracts for bounded whole-axis edits inside table footprints.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaLookupName, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedReference, ParsedStructuredReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetError, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings,
    WorkbookVersionId,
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

fn engine(runtime: u128) -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(runtime)?,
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

fn table_column_node(
    id: usize,
    table: &str,
    column: &str,
) -> Result<FormulaNode<ParsedReference>, Box<dyn Error>> {
    Ok(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Reference(ParsedReference::Structured(
            ParsedStructuredReference::column(lookup(table)?, lookup(column)?),
        )),
    ))
}

fn sum_table_column(table: &str, column: &str) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::SUM,
                arguments: vec![FormulaArgument::Expression(Box::new(table_column_node(
                    0, table, column,
                )?))],
            },
        ),
    )?)
}

fn current_row_formula(column: &str) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(0),
            FormulaNodeKind::Reference(ParsedReference::Structured(
                ParsedStructuredReference::current_row(lookup(column)?),
            )),
        ),
    )?)
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one row lifecycle keeps geometry, current-row meaning, rejection, and retained state directly comparable"
)]
fn internal_row_edits_resize_the_data_body_and_preserve_current_row_meaning()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine(115)?;
    let created = engine.publish(engine.prepare_command(
        WorkbookCommand::CreateTable {
            name: TableName::from_normalized("sales")?,
            range: range(0, 0, 5, 2)?,
            columns: vec![
                TableColumnName::from_normalized("item")?,
                TableColumnName::from_normalized("amount")?,
            ],
        },
        epoch(2)?,
    )?)?;
    let CommandResult::TableCreated { table_id, .. } = created.command_result() else {
        return Err("table creation must return an identity".into());
    };
    let sum = address(0, 4)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 1)?,
                    value: number(10.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 1)?,
                    value: number(20.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(3, 1)?,
                    value: number(30.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(4, 1)?,
                    value: number(40.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: address(3, 0)?,
                    formula: current_row_formula("amount")?,
                },
                WorkbookCommand::SetCellFormula {
                    address: sum,
                    formula: sum_table_column("sales", "amount")?,
                },
            ],
        },
        epoch(3)?,
    )?)?;
    let retained_before_insert = engine.current_version();

    let inserted = engine.publish(engine.prepare_command(
        WorkbookCommand::InsertRows {
            sheet_id: SheetId::new(1)?,
            start_row: 3,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        epoch(4)?,
    )?)?;
    assert_eq!(
        inserted
            .version()
            .canonical()
            .table(*table_id)
            .ok_or("table must remain")?
            .range(),
        range(0, 0, 6, 2)?
    );
    assert_eq!(
        inserted.version().calculation().cell_value(sum),
        Some(&number(100.0)?)
    );
    assert_eq!(
        inserted.version().calculation().cell_value(address(4, 0)?),
        Some(&number(30.0)?)
    );
    assert_eq!(
        retained_before_insert
            .canonical()
            .table(*table_id)
            .ok_or("retained table must remain")?
            .range(),
        range(0, 0, 5, 2)?
    );

    let deleted = engine.publish(engine.prepare_command(
        WorkbookCommand::DeleteRows {
            sheet_id: SheetId::new(1)?,
            start_row: 2,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        epoch(5)?,
    )?)?;
    assert_eq!(
        deleted
            .version()
            .canonical()
            .table(*table_id)
            .ok_or("table must remain")?
            .range(),
        range(0, 0, 5, 2)?
    );
    assert_eq!(
        deleted.version().calculation().cell_value(sum),
        Some(&number(80.0)?)
    );
    assert_eq!(
        deleted.version().calculation().cell_value(address(3, 0)?),
        Some(&number(30.0)?)
    );

    let before_rejection = engine.current_version();
    let rejection = engine.prepare_command(
        WorkbookCommand::DeleteRows {
            sheet_id: SheetId::new(1)?,
            start_row: 1,
            count: NonZeroU32::new(4).ok_or("count must be non-zero")?,
        },
        epoch(6)?,
    );
    assert_eq!(
        rejection.err(),
        Some(PrepareError::StructuralEditTouchesTable {
            table_id: *table_id,
        })
    );
    assert_eq!(engine.current_version().id(), before_rejection.id());
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one lifecycle keeps inserted, surviving, deleted, and retained column identities directly comparable"
)]
fn internal_column_edits_allocate_and_remove_stable_column_identities() -> Result<(), Box<dyn Error>>
{
    let mut engine = engine(116)?;
    let created = engine.publish(engine.prepare_command(
        WorkbookCommand::CreateTable {
            name: TableName::from_normalized("sales")?,
            range: range(0, 2, 4, 5)?,
            columns: vec![
                TableColumnName::from_normalized("item")?,
                TableColumnName::from_normalized("amount")?,
                TableColumnName::from_normalized("tax")?,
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
    let item_id = column_ids[0];
    let amount_id = column_ids[1];
    let tax_id = column_ids[2];
    let amount_sum = address(0, 0)?;
    let tax_sum = address(1, 0)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 3)?,
                    value: number(10.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 3)?,
                    value: number(20.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(3, 3)?,
                    value: number(30.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 4)?,
                    value: number(1.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 4)?,
                    value: number(2.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(3, 4)?,
                    value: number(3.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: amount_sum,
                    formula: sum_table_column("sales", "amount")?,
                },
                WorkbookCommand::SetCellFormula {
                    address: tax_sum,
                    formula: sum_table_column("sales", "tax")?,
                },
            ],
        },
        epoch(3)?,
    )?)?;
    let retained_before_insert = engine.current_version();

    let inserted = engine.publish(engine.prepare_command(
        WorkbookCommand::InsertColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 3,
            count: NonZeroU32::new(2).ok_or("count must be non-zero")?,
        },
        epoch(4)?,
    )?)?;
    let inserted_table = inserted
        .version()
        .canonical()
        .table(*table_id)
        .ok_or("table must remain")?;
    assert_eq!(inserted_table.range(), range(0, 2, 4, 7)?);
    assert_eq!(
        inserted_table
            .columns()
            .iter()
            .map(|column| column.name().display())
            .collect::<Vec<_>>(),
        vec!["item", "Column1", "Column2", "amount", "tax"]
    );
    assert_eq!(inserted_table.columns()[0].id(), item_id);
    assert_eq!(inserted_table.columns()[3].id(), amount_id);
    assert_eq!(inserted_table.columns()[4].id(), tax_id);
    assert_ne!(inserted_table.columns()[1].id(), amount_id);
    assert_ne!(inserted_table.columns()[2].id(), tax_id);
    assert_eq!(
        inserted.version().canonical().cell(address(0, 3)?),
        Some(&msheet_next_workbook::CellContent::Literal(
            ScalarValue::Text("Column1".to_owned())
        ))
    );
    assert_eq!(
        inserted.version().calculation().cell_value(amount_sum),
        Some(&number(60.0)?)
    );
    assert_eq!(
        inserted.version().calculation().cell_value(tax_sum),
        Some(&number(6.0)?)
    );
    assert_eq!(
        retained_before_insert
            .canonical()
            .table(*table_id)
            .ok_or("retained table must remain")?
            .columns()
            .len(),
        3
    );

    let retained_inserted = engine.current_version();
    let deleted = engine.publish(engine.prepare_command(
        WorkbookCommand::DeleteColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 5,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        epoch(5)?,
    )?)?;
    let deleted_table = deleted
        .version()
        .canonical()
        .table(*table_id)
        .ok_or("table must remain")?;
    assert_eq!(deleted_table.range(), range(0, 2, 4, 6)?);
    assert!(deleted_table.column(amount_id).is_none());
    assert!(deleted_table.column(tax_id).is_some());
    assert_eq!(
        deleted
            .version()
            .canonical()
            .formula_text(amount_sum)
            .as_deref(),
        Some("=SUM(#REF!)")
    );
    assert_eq!(
        deleted.version().calculation().cell_value(amount_sum),
        Some(&ScalarValue::Error(SpreadsheetError::Reference))
    );
    assert_eq!(
        deleted
            .version()
            .canonical()
            .formula_text(tax_sum)
            .as_deref(),
        Some("=SUM(sales[tax])")
    );
    assert_eq!(
        deleted.version().calculation().cell_value(tax_sum),
        Some(&number(6.0)?)
    );
    assert_eq!(
        retained_inserted.calculation().cell_value(amount_sum),
        Some(&number(60.0)?)
    );

    let before_rejection = engine.current_version();
    let rejection = engine.prepare_command(
        WorkbookCommand::DeleteColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 2,
            count: NonZeroU32::new(4).ok_or("count must be non-zero")?,
        },
        epoch(6)?,
    );
    assert_eq!(
        rejection.err(),
        Some(PrepareError::StructuralEditTouchesTable {
            table_id: *table_id,
        })
    );
    assert_eq!(engine.current_version().id(), before_rejection.id());
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "the four complete-owner partial edits form one round-trip regression contract"
)]
fn complete_owner_partial_shifts_still_translate_table_metadata() -> Result<(), Box<dyn Error>> {
    let mut engine = engine(117)?;
    let created = engine.publish(engine.prepare_command(
        WorkbookCommand::CreateTable {
            name: TableName::from_normalized("sales")?,
            range: range(2, 2, 5, 4)?,
            columns: vec![
                TableColumnName::from_normalized("item")?,
                TableColumnName::from_normalized("amount")?,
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
    let original_ids = column_ids.clone();

    engine.publish(engine.prepare_command(
        WorkbookCommand::InsertCellsDown {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
            start_column: 2,
            column_count: NonZeroU32::new(2).ok_or("count must be non-zero")?,
        },
        epoch(3)?,
    )?)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::InsertCellsRight {
            sheet_id: SheetId::new(1)?,
            start_row: 3,
            row_count: NonZeroU32::new(3).ok_or("count must be non-zero")?,
            start_column: 0,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        epoch(4)?,
    )?)?;
    assert_eq!(
        engine
            .current_version()
            .canonical()
            .table(*table_id)
            .ok_or("table must remain")?
            .range(),
        range(3, 3, 6, 5)?
    );

    engine.publish(engine.prepare_command(
        WorkbookCommand::DeleteCellsUp {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
            start_column: 3,
            column_count: NonZeroU32::new(2).ok_or("count must be non-zero")?,
        },
        epoch(5)?,
    )?)?;
    engine.publish(engine.prepare_command(
        WorkbookCommand::DeleteCellsLeft {
            sheet_id: SheetId::new(1)?,
            start_row: 2,
            row_count: NonZeroU32::new(3).ok_or("count must be non-zero")?,
            start_column: 0,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        epoch(6)?,
    )?)?;
    let current = engine.current_version();
    let restored = current
        .canonical()
        .table(*table_id)
        .ok_or("table must remain")?;
    assert_eq!(restored.range(), range(2, 2, 5, 4)?);
    assert_eq!(
        restored
            .columns()
            .iter()
            .map(msheet_next_workbook::TableColumn::id)
            .collect::<Vec<_>>(),
        original_ids
    );
    assert_eq!(
        current.canonical().cell(address(2, 2)?),
        Some(&msheet_next_workbook::CellContent::Literal(
            ScalarValue::Text("item".to_owned())
        ))
    );
    Ok(())
}
