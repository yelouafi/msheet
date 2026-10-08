//! Reproducible wall-clock baseline for sparse bounded-range aggregation.

use std::error::Error;
use std::hint::black_box;
use std::time::{Duration, Instant};

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode,
    FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference, ParsedReference,
    ParsedSheetReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetNumber,
    TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

const DEFAULT_POPULATED_VALUES: u32 = 10_000;
const DEFAULT_FORMULAS: u32 = 1_000;
const DEFAULT_ITERATIONS: u32 = 5;
const RANGE_ROWS: u32 = 1_000_000;

fn main() -> Result<(), Box<dyn Error>> {
    let populated_values = argument(1, DEFAULT_POPULATED_VALUES)?;
    let formula_count = argument(2, DEFAULT_FORMULAS)?;
    let iterations = argument(3, DEFAULT_ITERATIONS)?;
    if populated_values == 0 || formula_count == 0 || iterations == 0 {
        return Err("benchmark counts must be non-zero".into());
    }
    let mut engine = engine()?;
    let mut commands = Vec::with_capacity(usize::try_from(populated_values + formula_count)?);
    for index in 0..populated_values {
        let row = u64::from(index) * u64::from(RANGE_ROWS) / u64::from(populated_values);
        commands.push(WorkbookCommand::SetCellLiteral {
            address: address(u32::try_from(row)?, 0)?,
            value: number(1.0)?,
        });
    }
    for row in 0..formula_count {
        commands.push(WorkbookCommand::SetCellFormula {
            address: address(row, 1)?,
            formula: sum_formula()?,
        });
    }

    let load_started = Instant::now();
    let load = engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?;
    let load_preparation = load_started.elapsed();
    engine.publish(load)?;
    let warmup = engine.prepare_command(WorkbookCommand::Recalculate, epoch(3)?)?;
    engine.publish(warmup)?;

    let mut samples = Vec::with_capacity(usize::try_from(iterations)?);
    for iteration in 0..iterations {
        let started = Instant::now();
        let recalculation = engine.prepare_command(
            WorkbookCommand::Recalculate,
            epoch(u128::from(iteration) + 4)?,
        )?;
        samples.push(started.elapsed());
        let publication = engine.publish(recalculation)?;
        black_box(publication.version().calculation());
    }
    samples.sort_unstable();
    println!("populated_values={populated_values}");
    println!("formula_count={formula_count}");
    println!("range_rows={RANGE_ROWS}");
    println!("iterations={iterations}");
    println!("batch_prepare_ms={}", load_preparation.as_millis());
    print_sample("recalculate_min", samples[0]);
    print_sample("recalculate_median", samples[samples.len() / 2]);
    print_sample("recalculate_max", samples[samples.len() - 1]);
    println!(
        "range_descriptor_count={}",
        engine.current_version().formula_count()
    );
    Ok(())
}

fn argument(index: usize, default: u32) -> Result<u32, Box<dyn Error>> {
    std::env::args().nth(index).map_or(Ok(default), |value| {
        value.parse::<u32>().map_err(Into::into)
    })
}

fn print_sample(name: &str, duration: Duration) {
    println!("{name}_us={}", duration.as_micros());
}

fn number(value: f64) -> Result<ScalarValue, Box<dyn Error>> {
    SpreadsheetNumber::new(value)
        .map(ScalarValue::Number)
        .ok_or_else(|| "fixture number must be finite".into())
}

fn address(row: u32, column: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, column),
    ))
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
                    FormulaNodeKind::Reference(ParsedReference::Range(ParsedRangeReference::new(
                        ParsedSheetReference::Current,
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(0),
                        AxisReference::Absolute(RANGE_ROWS - 1),
                        AxisReference::Absolute(0),
                    ))),
                )))],
            },
        ),
    )?)
}

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(93)?,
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
        DeterministicRandomSeed::new([u8::try_from(token % 256)?; 32]),
        SemanticContractVersion::MsheetFormulaV1,
    ))
}
