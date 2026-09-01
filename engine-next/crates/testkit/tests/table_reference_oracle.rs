//! Independent eager-oracle coverage for stable table-column references.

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
use msheet_next_testkit::EagerWorkbookOracle;
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, TableColumnName, TableName, WorkbookCommand, WorkbookEngine,
    Worksheet,
};

fn sheet() -> Result<Worksheet, Box<dyn Error>> {
    Ok(Worksheet::new(
        SheetId::new(1)?,
        SheetName::from_normalized("sheet1")?,
    ))
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
}

fn range(end_row: u32) -> Result<CellRange, Box<dyn Error>> {
    Ok(CellRange::new(
        SheetId::new(1)?,
        CellCoordinate::new(0, 0),
        CellCoordinate::new(end_row, 2),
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

fn lookup(value: &str) -> Result<FormulaLookupName, Box<dyn Error>> {
    Ok(FormulaLookupName::from_normalized(value)?)
}

fn sum_formula() -> Result<ParsedFormula, Box<dyn Error>> {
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

fn apply_both(
    engine: &mut WorkbookEngine,
    oracle: &mut EagerWorkbookOracle,
    command: WorkbookCommand,
    token: u128,
) -> Result<(), Box<dyn Error>> {
    let next_epoch = epoch(token)?;
    let production =
        engine.publish(engine.prepare_command(command.clone(), next_epoch.clone())?)?;
    let oracle_result = oracle.apply(command, &next_epoch)?;
    assert_eq!(production.command_result(), &oracle_result);
    assert_eq!(production.version().canonical().tables(), oracle.tables());
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one oracle lifecycle keeps stable binding across rename and resize directly comparable"
)]
fn stable_table_references_match_the_independent_eager_oracle() -> Result<(), Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(112)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings, sheet()?),
        epoch(1)?,
    )?;
    let mut oracle = EagerWorkbookOracle::new(sheet()?)?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::CreateTable {
            name: TableName::from_normalized("sales")?,
            range: range(4)?,
            columns: vec![
                TableColumnName::from_normalized("item")?,
                TableColumnName::from_normalized("amount")?,
            ],
        },
        2,
    )?;
    let formula_address = address(0, 3)?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::SetCellLiteral {
                    address: address(1, 1)?,
                    value: number(3.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(2, 1)?,
                    value: number(5.0)?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(3, 1)?,
                    value: number(7.0)?,
                },
                WorkbookCommand::SetCellFormula {
                    address: formula_address,
                    formula: sum_formula()?,
                },
            ],
        },
        3,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        oracle.calculated_value(formula_address)
    );
    assert_eq!(
        oracle.calculated_value(formula_address),
        Some(&number(15.0)?)
    );
    for row in 1..4 {
        assert_eq!(
            engine.current_version().range_dependents(address(row, 1)?),
            oracle.dependents(address(row, 1)?)
        );
    }

    let table = oracle.tables().first().ok_or("oracle table must exist")?;
    let table_id = table.id();
    let column_id = table
        .columns()
        .get(1)
        .ok_or("amount column must exist")?
        .id();
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::Batch {
            commands: vec![
                WorkbookCommand::RenameTable {
                    table_id,
                    name: TableName::from_normalized("orders")?,
                },
                WorkbookCommand::RenameTableColumn {
                    table_id,
                    column_id,
                    name: TableColumnName::from_normalized("total")?,
                },
                WorkbookCommand::SetCellLiteral {
                    address: address(4, 1)?,
                    value: number(11.0)?,
                },
                WorkbookCommand::ResizeTable {
                    table_id,
                    range: range(5)?,
                },
            ],
        },
        4,
    )?;
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        oracle.calculated_value(formula_address)
    );
    assert_eq!(
        oracle.calculated_value(formula_address),
        Some(&number(26.0)?)
    );
    let header_address = address(0, 1)?;
    assert!(oracle.content_matches(
        header_address,
        engine.current_version().canonical().cell(header_address)
    ));
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::SetCellLiteral {
            address: header_address,
            value: ScalarValue::Text("item".to_owned()),
        },
        5,
    )?;
    assert_eq!(
        oracle.cell(header_address),
        Some(&ScalarValue::Text("item2".to_owned()))
    );
    assert!(oracle.content_matches(
        header_address,
        engine.current_version().canonical().cell(header_address)
    ));
    assert!(oracle.content_matches(
        formula_address,
        engine.current_version().canonical().cell(formula_address)
    ));
    assert_eq!(
        oracle.calculated_value(formula_address),
        Some(&number(26.0)?)
    );

    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::ClearCell {
            address: header_address,
        },
        6,
    )?;
    assert_eq!(
        oracle.cell(header_address),
        Some(&ScalarValue::Text("Column1".to_owned()))
    );
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::SetCellLiteral {
            address: header_address,
            value: number(123.0)?,
        },
        7,
    )?;
    assert_eq!(
        oracle.cell(header_address),
        Some(&ScalarValue::Text("123".to_owned()))
    );
    assert!(oracle.content_matches(
        header_address,
        engine.current_version().canonical().cell(header_address)
    ));

    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::DeleteTable { table_id },
        8,
    )?;
    assert!(oracle.tables().is_empty());
    assert!(oracle.content_matches(
        formula_address,
        engine.current_version().canonical().cell(formula_address)
    ));
    assert_eq!(
        engine
            .current_version()
            .calculation()
            .cell_value(formula_address),
        oracle.calculated_value(formula_address)
    );
    assert_eq!(
        oracle.calculated_value(formula_address),
        Some(&number(26.0)?)
    );
    Ok(())
}

#[test]
#[allow(
    clippy::too_many_lines,
    reason = "one oracle lifecycle compares translation, internal row/column edits, rejection, and generated headers"
)]
fn table_structural_policy_matches_independent_rectangle_projection() -> Result<(), Box<dyn Error>>
{
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    let mut engine = WorkbookEngine::new(
        RuntimeId::new(113)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(settings, sheet()?),
        epoch(1)?,
    )?;
    let mut oracle = EagerWorkbookOracle::new(sheet()?)?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::CreateTable {
            name: TableName::from_normalized("sales")?,
            range: range(4)?,
            columns: vec![
                TableColumnName::from_normalized("item")?,
                TableColumnName::from_normalized("amount")?,
            ],
        },
        2,
    )?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::InsertRows {
            sheet_id: SheetId::new(1)?,
            start_row: 0,
            count: NonZeroU32::new(2).ok_or("count must be non-zero")?,
        },
        3,
    )?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::InsertColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 0,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        4,
    )?;
    let table = oracle.tables().first().ok_or("oracle table must remain")?;
    assert_eq!(table.range().start(), CellCoordinate::new(2, 1));
    assert_eq!(table.range().end_exclusive(), CellCoordinate::new(6, 3));

    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::InsertRows {
            sheet_id: SheetId::new(1)?,
            start_row: 3,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        5,
    )?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::InsertColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 2,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        6,
    )?;
    let table = oracle.tables().first().ok_or("oracle table must remain")?;
    assert_eq!(table.range().start(), CellCoordinate::new(2, 1));
    assert_eq!(table.range().end_exclusive(), CellCoordinate::new(7, 4));
    assert_eq!(table.columns()[1].name().display(), "Column1");
    assert!(oracle.content_matches(
        address(2, 2)?,
        engine.current_version().canonical().cell(address(2, 2)?)
    ));

    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::DeleteRows {
            sheet_id: SheetId::new(1)?,
            start_row: 4,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        7,
    )?;
    apply_both(
        &mut engine,
        &mut oracle,
        WorkbookCommand::DeleteColumns {
            sheet_id: SheetId::new(1)?,
            start_column: 3,
            count: NonZeroU32::new(1).ok_or("count must be non-zero")?,
        },
        8,
    )?;
    let table = oracle.tables().first().ok_or("oracle table must remain")?;
    assert_eq!(table.range().end_exclusive(), CellCoordinate::new(6, 3));
    assert_eq!(table.columns().len(), 2);

    let command = WorkbookCommand::DeleteColumns {
        sheet_id: SheetId::new(1)?,
        start_column: 1,
        count: NonZeroU32::new(2).ok_or("count must be non-zero")?,
    };
    let next_epoch = epoch(9)?;
    let production_error = engine
        .prepare_command(command.clone(), next_epoch.clone())
        .err();
    let oracle_error = oracle.apply(command, &next_epoch).err();
    assert_eq!(production_error, oracle_error);

    let command = WorkbookCommand::CopyRange {
        source: CellRange::new(
            SheetId::new(1)?,
            CellCoordinate::new(2, 1),
            CellCoordinate::new(3, 2),
        )?,
        target_start: address(8, 0)?,
        name_conflict_resolutions: Vec::new(),
    };
    let next_epoch = epoch(10)?;
    let production_error = engine
        .prepare_command(command.clone(), next_epoch.clone())
        .err();
    let oracle_error = oracle.apply(command, &next_epoch).err();
    assert_eq!(production_error, oracle_error);
    Ok(())
}
