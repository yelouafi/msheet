//! Reproducible wall-clock baseline for mixed scalar-function recalculation.

use std::error::Error;
use std::hint::black_box;
use std::time::{Duration, Instant};

use msheet_next_formula::{
    FormulaArgument, FormulaFunctionId, FormulaIrVersion, FormulaNode, FormulaNodeId,
    FormulaNodeKind, ParsedFormula, ParsedReference,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetNumber,
    TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

const DEFAULT_FORMULA_COUNT: u32 = 10_000;
const DEFAULT_ITERATIONS: u32 = 5;
const FUNCTION_VARIANTS: u32 = 16;

fn main() -> Result<(), Box<dyn Error>> {
    let formula_count = argument(1, DEFAULT_FORMULA_COUNT)?;
    let iterations = argument(2, DEFAULT_ITERATIONS)?;
    if iterations == 0 {
        return Err("benchmark iterations must be non-zero".into());
    }
    let mut engine = engine()?;
    let commands = (0..formula_count)
        .map(|row| {
            Ok(WorkbookCommand::SetCellFormula {
                address: address(row)?,
                formula: mixed_function_formula(row)?,
            })
        })
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?;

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
    let minimum = samples.first().copied().ok_or("benchmark has a sample")?;
    let median = samples
        .get(samples.len() / 2)
        .copied()
        .ok_or("benchmark has a median")?;
    let maximum = samples.last().copied().ok_or("benchmark has a sample")?;

    println!("formula_count={formula_count}");
    println!("function_variants={FUNCTION_VARIANTS}");
    println!("iterations={iterations}");
    println!("batch_prepare_ms={}", load_preparation.as_millis());
    print_sample("recalculate_min", minimum);
    print_sample("recalculate_median", median);
    print_sample("recalculate_max", maximum);
    println!(
        "current_formula_count={}",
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

fn engine() -> Result<WorkbookEngine, Box<dyn Error>> {
    let settings = WorkbookSemanticSettings::new(
        SemanticContractVersion::MsheetFormulaV1,
        DateSystem::Excel1900,
        LocaleId::new("en-US")?,
        DateOrder::MonthDayYear,
    );
    Ok(WorkbookEngine::new(
        RuntimeId::new(91)?,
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

fn address(row: u32) -> Result<CellAddress, Box<dyn Error>> {
    Ok(CellAddress::new(
        SheetId::new(1)?,
        CellCoordinate::new(row, 0),
    ))
}

fn mixed_function_formula(index: u32) -> Result<ParsedFormula, Box<dyn Error>> {
    match index % FUNCTION_VARIANTS {
        0 => function_formula(FormulaFunctionId::RAND, &[]),
        1 => function_formula(FormulaFunctionId::ABS, &[-12.5]),
        2 => function_formula(FormulaFunctionId::SIGN, &[-0.25]),
        3 => function_formula(FormulaFunctionId::SQRT, &[81.0]),
        4 => function_formula(FormulaFunctionId::ROUND, &[123.456, 2.0]),
        5 => function_formula(FormulaFunctionId::INT, &[-8.9]),
        6 => function_formula(FormulaFunctionId::TRUNC, &[-8.9]),
        7 => function_formula(FormulaFunctionId::TRUNC, &[31_415.926_54, -2.0]),
        8 => function_formula(FormulaFunctionId::MOD, &[-3.0, 2.0]),
        9 => function_formula(FormulaFunctionId::POWER, &[2.0, 10.0]),
        10 => function_formula(FormulaFunctionId::PI, &[]),
        11 => function_formula(FormulaFunctionId::EXP, &[2.0]),
        12 => function_formula(FormulaFunctionId::LN, &[2.0]),
        13 => function_formula(FormulaFunctionId::LOG10, &[100_000.0]),
        14 => function_formula(FormulaFunctionId::LOG, &[1000.0]),
        _ => function_formula(FormulaFunctionId::LOG, &[8.0, 2.0]),
    }
}

fn function_formula(
    function_id: FormulaFunctionId,
    values: &[f64],
) -> Result<ParsedFormula, Box<dyn Error>> {
    let arguments = values
        .iter()
        .enumerate()
        .map(|(index, value)| {
            let value = SpreadsheetNumber::new(*value).ok_or("fixture value must be finite")?;
            Ok(FormulaArgument::Expression(Box::new(FormulaNode::new(
                FormulaNodeId::new(index),
                FormulaNodeKind::Scalar(ScalarValue::Number(value)),
            ))))
        })
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?;
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::<ParsedReference>::new(
            FormulaNodeId::new(values.len()),
            FormulaNodeKind::Function {
                function_id,
                arguments,
            },
        ),
    )?)
}
