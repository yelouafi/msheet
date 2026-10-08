//! Black-box contracts for the minimal canonical table and structured-reference spine.

use std::error::Error;
use std::num::NonZeroU32;

use msheet_next_formula::{
    FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaLookupName, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedReference, ParsedStructuredReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, CellRange, DateOrder, DateSystem,
    DeterministicRandomSeed, EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion,
    SheetId, SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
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

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(111)?,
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

fn create_sales_table() -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::CreateTable {
        name: TableName::from_normalized("sales")?,
        range: range(0, 0, 4, 2)?,
        columns: vec![
            TableColumnName::from_normalized("item")?,
            TableColumnName::from_normalized("amount")?,
        ],
    })
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one lifecycle contract keeps binding, rename, resize, and deletion identity continuity visible"
)]
fn structured_references_follow_stable_table_and_column_identities() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let created = engine.publish(engine.prepare_command(create_sales_table()?, epoch(2)?)?)?;
    let CommandResult::TableCreated {
        table_id,
        column_ids,
    } = created.command_result()
    else {
        return Err("table creation must return stable identities".into());
    };
    let amount_id = *column_ids.get(1).ok_or("amount identity must exist")?;
    let sum = address(0, 3)?;
    let current_row = address(1, 0)?;
    let publication = engine.publish(engine.prepare_command(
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
                WorkbookCommand::SetCellFormula {
                    address: sum,
                    formula: sum_table_column("sales", "amount")?,
                },
                WorkbookCommand::SetCellFormula {
                    address: current_row,
                    formula: current_row_formula("amount")?,
                },
            ],
        },
        epoch(3)?,
    )?)?;
    assert_eq!(
        publication.version().calculation().cell_value(sum),
        Some(&number(60.0)?)
    );
    assert_eq!(
        publication.version().calculation().cell_value(current_row),
        Some(&number(10.0)?)
    );
    assert_eq!(
        publication.version().range_precedents(sum),
        &[range(1, 1, 4, 2)?]
    );
    assert_eq!(
        publication.version().precedents(current_row),
        &[address(1, 1)?]
    );

    let renamed = engine.publish(engine.prepare_command(
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::RenameTable {
                    table_id: *table_id,
                    name: TableName::from_normalized("orders")?,
                },
                WorkbookCommand::RenameTableColumn {
                    table_id: *table_id,
                    column_id: amount_id,
                    name: TableColumnName::from_normalized("total")?,
                },
            ],
        },
        epoch(4)?,
    )?)?;
    assert_eq!(
        renamed.version().canonical().formula_text(sum).as_deref(),
        Some("=SUM(orders[total])")
    );
    assert_eq!(
        renamed
            .version()
            .canonical()
            .formula_text(current_row)
            .as_deref(),
        Some("=[@total]")
    );
    assert_eq!(
        renamed.version().calculation().cell_value(sum),
        Some(&number(60.0)?)
    );

    engine.publish(engine.prepare_command(
        WorkbookCommand::SetCellLiteral {
            address: address(4, 1)?,
            value: number(40.0)?,
        },
        epoch(5)?,
    )?)?;
    let resized = engine.publish(engine.prepare_command(
        WorkbookCommand::ResizeTable {
            table_id: *table_id,
            range: range(0, 0, 5, 2)?,
        },
        epoch(6)?,
    )?)?;
    assert_eq!(
        resized.version().calculation().cell_value(sum),
        Some(&number(100.0)?)
    );
    assert_eq!(
        resized.version().range_precedents(sum),
        &[range(1, 1, 5, 2)?]
    );
    let retained_resized = resized.version().clone();

    let deleted = engine.publish(engine.prepare_command(
        WorkbookCommand::DeleteTable {
            table_id: *table_id,
        },
        epoch(7)?,
    )?)?;
    assert_eq!(
        deleted.version().calculation().cell_value(sum),
        Some(&number(100.0)?)
    );
    assert_eq!(
        deleted.version().canonical().formula_text(sum).as_deref(),
        Some("=SUM('sheet1'!R2C2:R5C2)")
    );
    assert_eq!(
        deleted
            .version()
            .canonical()
            .formula_text(current_row)
            .as_deref(),
        Some("='sheet1'!R[0]C2")
    );
    assert_eq!(
        retained_resized.canonical().formula_text(sum).as_deref(),
        Some("=SUM(orders[total])")
    );
    assert_eq!(
        retained_resized.calculation().cell_value(sum),
        Some(&number(100.0)?)
    );
    Ok(())
}

#[test]
fn structural_edits_translate_or_expand_tables_while_header_copy_stays_rejected()
-> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let created = engine.publish(engine.prepare_command(create_sales_table()?, epoch(2)?)?)?;
    let CommandResult::TableCreated { table_id, .. } = created.command_result() else {
        return Err("table creation must return an identity".into());
    };
    let shifted = engine.publish(engine.prepare_command(
        WorkbookCommand::InsertRows {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            count: NonZeroU32::new(2).ok_or("count must be non-zero")?,
        },
        epoch(3)?,
    )?)?;
    assert_eq!(
        shifted
            .version()
            .canonical()
            .table(*table_id)
            .ok_or("table must remain")?
            .range(),
        range(2, 0, 6, 2)?
    );
    let retained_before_column = engine.current_version();
    let inserted = engine.publish(engine.prepare_command(
        WorkbookCommand::InsertColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 1,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        epoch(4)?,
    )?)?;
    let expanded = inserted
        .version()
        .canonical()
        .table(*table_id)
        .ok_or("table must remain")?;
    assert_eq!(expanded.range(), range(2, 0, 6, 3)?);
    assert_eq!(
        expanded
            .columns()
            .iter()
            .map(|column| column.name().display())
            .collect::<Vec<_>>(),
        vec!["item", "Column1", "amount"]
    );
    assert_eq!(
        retained_before_column
            .canonical()
            .table(*table_id)
            .ok_or("retained table must remain")?
            .range(),
        range(2, 0, 6, 2)?
    );
    let copied = engine.prepare_command(
        WorkbookCommand::CopyRange {
            source: range(2, 0, 3, 1)?,
            target_start: address(8, 0)?,
            name_conflict_resolutions: Vec::new(),
        },
        epoch(5)?,
    );
    assert_eq!(
        copied.err(),
        Some(PrepareError::StructuralEditTouchesTable {
            table_id: *table_id,
        })
    );
    Ok(())
}
