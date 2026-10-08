//! Reproducible wall-clock baseline for formula-heavy structural preparation.

use std::error::Error;
use std::hint::black_box;
use std::time::Instant;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedCellReference, ParsedFormula, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, SemanticContractVersion, SheetId, TimeZoneId,
    WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, CommandResult, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

const DEFAULT_FORMULA_COUNT: u32 = 5_000;

fn main() -> Result<(), Box<dyn Error>> {
    let formula_count = std::env::args()
        .nth(1)
        .map_or(Ok(DEFAULT_FORMULA_COUNT), |value| value.parse::<u32>())?;
    let mut engine = engine()?;
    let add_sheet = engine.prepare_command(
        WorkbookCommand::AddSheet {
            name: SheetName::from_normalized("unrelated")?,
        },
        epoch(2)?,
    )?;
    let added_sheet = engine.publish(add_sheet)?;
    let CommandResult::SheetAdded {
        sheet_id: unrelated_sheet_id,
    } = added_sheet.command_result()
    else {
        return Err("add-sheet benchmark setup returned an unexpected result".into());
    };
    let impacted_formula_count = formula_count / 2;
    let unrelated_formula_count = formula_count - impacted_formula_count;
    let impacted = (0..impacted_formula_count).map(|row| {
        Ok(WorkbookCommand::SetCellFormula {
            address: address(SheetId::new(1)?, row, 1),
            formula: absolute_value_formula(row, 0)?,
        })
    });
    let unrelated = (0..unrelated_formula_count).map(|row| {
        Ok(WorkbookCommand::SetCellFormula {
            address: address(*unrelated_sheet_id, row, 1),
            formula: absolute_value_formula(row, 0)?,
        })
    });
    let load_commands = impacted
        .chain(unrelated)
        .map(|command| command.map_err(|error: Box<dyn Error>| error))
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?;

    let load_started = Instant::now();
    let load = engine.prepare_command(
        WorkbookCommand::Batch {
            commands: load_commands,
        },
        epoch(3)?,
    )?;
    let load_preparation = load_started.elapsed();
    engine.publish(load)?;
    let retained = engine.current_version();

    let insert_started = Instant::now();
    let insertion = engine.prepare_command(
        WorkbookCommand::InsertRows {
            sheet_id: SheetId::new(1)?,
            start_row: impacted_formula_count / 2,
            count: std::num::NonZeroU32::new(1).ok_or("fixture insertion count is non-zero")?,
        },
        epoch(4)?,
    )?;
    let insertion_preparation = insert_started.elapsed();
    let publication = engine.publish(insertion)?;

    black_box(retained.calculation());
    black_box(publication.version().calculation());
    println!("formula_count={formula_count}");
    println!("impacted_formula_count={impacted_formula_count}");
    println!("unrelated_formula_count={unrelated_formula_count}");
    println!("batch_prepare_ms={}", load_preparation.as_millis());
    println!(
        "insert_rows_prepare_ms={}",
        insertion_preparation.as_millis()
    );
    println!("retained_formula_count={}", retained.formula_count());
    println!(
        "current_formula_count={}",
        publication.version().formula_count()
    );
    Ok(())
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(81)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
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

fn address(sheet_id: SheetId, row: u32, column: u32) -> CellAddress {
    CellAddress::new(sheet_id, CellCoordinate::new(row, column))
}

fn absolute_value_formula(row: u32, column: u32) -> Result<ParsedFormula, Box<dyn Error>> {
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(1),
            FormulaNodeKind::Function {
                function_id: FormulaFunctionId::ABS,
                arguments: vec![FormulaArgument::Expression(Box::new(FormulaNode::new(
                    FormulaNodeId::new(0),
                    FormulaNodeKind::Reference(ParsedReference::Cell(ParsedCellReference::new(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(row),
                        AxisReference::Absolute(column),
                    ))),
                )))],
            },
        ),
    )?)
}
