//! Black-box contracts for origin-aware, range-consuming aggregates.

use std::error::Error;

use msheet_next_formula::{
    AxisReference, FormulaArgument, FormulaFunctionArity, FormulaFunctionId, FormulaIrVersion,
    FormulaNode, FormulaNodeId, FormulaNodeKind, ParsedFormula, ParsedRangeReference,
    ParsedReference, ParsedSheetReference, ReferenceKernelFormulaError,
};
use msheet_next_semantics::{
    CalculationEpoch, CellAddress, CellCoordinate, DateOrder, DateSystem, DeterministicRandomSeed,
    EpochId, LocaleId, RuntimeId, ScalarValue, SemanticContractVersion, SheetId, SpreadsheetError,
    SpreadsheetNumber, TimeZoneId, WorkbookSemanticSettings, WorkbookVersionId,
};
use msheet_next_workbook::{
    CanonicalWorkbook, PrepareError, SheetName, WorkbookCommand, WorkbookEngine, Worksheet,
};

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
        RuntimeId::new(93)?,
        WorkbookVersionId::new(1)?,
        CanonicalWorkbook::new(
            settings,
            Worksheet::new(SheetId::new(1)?, SheetName::from_normalized("sheet1")?),
        ),
        epoch(1)?,
    )?)
}

fn scalar_argument(id: usize, value: ScalarValue) -> FormulaArgument<ParsedReference> {
    FormulaArgument::Expression(Box::new(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Scalar(value),
    )))
}

fn range_argument(id: usize, start_row: u32, end_row: u32) -> FormulaArgument<ParsedReference> {
    FormulaArgument::Expression(Box::new(FormulaNode::new(
        FormulaNodeId::new(id),
        FormulaNodeKind::Reference(ParsedReference::Range(ParsedRangeReference::new(
            ParsedSheetReference::Current,
            AxisReference::Absolute(start_row),
            AxisReference::Absolute(0),
            AxisReference::Absolute(end_row),
            AxisReference::Absolute(0),
        ))),
    )))
}

fn aggregate_formula(
    function_id: FormulaFunctionId,
    arguments: Vec<FormulaArgument<ParsedReference>>,
) -> Result<ParsedFormula, Box<dyn Error>> {
    let root_id = arguments.len();
    Ok(ParsedFormula::new(
        FormulaIrVersion::V1,
        SemanticContractVersion::MsheetFormulaV1,
        FormulaNode::new(
            FormulaNodeId::new(root_id),
            FormulaNodeKind::Function {
                function_id,
                arguments,
            },
        ),
    )?)
}

fn set_formula(
    target: CellAddress,
    function_id: FormulaFunctionId,
    arguments: Vec<FormulaArgument<ParsedReference>>,
) -> Result<WorkbookCommand, Box<dyn Error>> {
    Ok(WorkbookCommand::SetCellFormula {
        address: target,
        formula: aggregate_formula(function_id, arguments)?,
    })
}

fn input_commands() -> Result<Vec<WorkbookCommand>, Box<dyn Error>> {
    let values = [
        number(2.0)?,
        ScalarValue::Boolean(true),
        ScalarValue::Text(String::from("3")),
        ScalarValue::Blank,
        ScalarValue::Text(String::new()),
        ScalarValue::Error(SpreadsheetError::DivisionByZero),
        number(8.0)?,
    ];
    values
        .into_iter()
        .enumerate()
        .map(|(row, value)| {
            Ok(WorkbookCommand::SetCellLiteral {
                address: address(u32::try_from(row)?, 0)?,
                value,
            })
        })
        .collect()
}

#[test]
fn aggregates_preserve_direct_versus_referenced_value_rules() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let cases = [
        (FormulaFunctionId::COUNT, 0, 2.0),
        (FormulaFunctionId::COUNTA, 1, 3.0),
        (FormulaFunctionId::MIN, 2, 1.0),
        (FormulaFunctionId::MAX, 3, 0.0),
        (FormulaFunctionId::AVERAGE, 4, 10.0),
    ];
    let direct_arguments = [
        vec![
            scalar_argument(0, ScalarValue::Boolean(true)),
            scalar_argument(1, ScalarValue::Text(String::from("3"))),
            scalar_argument(2, ScalarValue::Error(SpreadsheetError::DivisionByZero)),
            scalar_argument(3, number(4.0)?),
        ],
        vec![
            scalar_argument(0, ScalarValue::Blank),
            scalar_argument(1, ScalarValue::Text(String::new())),
            scalar_argument(2, ScalarValue::Error(SpreadsheetError::NotAvailable)),
            scalar_argument(3, ScalarValue::Boolean(false)),
        ],
        vec![
            scalar_argument(0, ScalarValue::Boolean(true)),
            scalar_argument(1, number(2.0)?),
        ],
        vec![
            scalar_argument(0, ScalarValue::Boolean(false)),
            scalar_argument(1, number(-2.0)?),
        ],
        vec![
            scalar_argument(0, ScalarValue::Boolean(true)),
            scalar_argument(1, ScalarValue::Text(String::from("12"))),
            scalar_argument(2, number(10.0)?),
        ],
    ];
    let mut commands = Vec::new();
    for ((function_id, column, _), arguments) in cases.iter().zip(direct_arguments) {
        commands.push(set_formula(address(10, *column)?, *function_id, arguments)?);
    }
    let publication =
        engine.publish(engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?)?;
    for (_, column, expected) in cases {
        assert_eq!(
            publication
                .version()
                .calculation()
                .cell_value(address(10, column)?),
            Some(&number(expected)?)
        );
    }
    Ok(())
}

#[test]
fn aggregates_stream_ranges_with_distinct_error_and_empty_rules() -> Result<(), Box<dyn Error>> {
    let mut engine = engine()?;
    let mut commands = input_commands()?;
    let cases = [
        (FormulaFunctionId::COUNT, 0, 0, 6, number(2.0)?),
        (FormulaFunctionId::COUNTA, 1, 0, 6, number(6.0)?),
        (FormulaFunctionId::MIN, 2, 0, 4, number(2.0)?),
        (FormulaFunctionId::MAX, 3, 0, 4, number(2.0)?),
        (FormulaFunctionId::AVERAGE, 4, 0, 4, number(2.0)?),
        (
            FormulaFunctionId::AVERAGE,
            5,
            1,
            4,
            ScalarValue::Error(SpreadsheetError::DivisionByZero),
        ),
        (
            FormulaFunctionId::MIN,
            6,
            0,
            6,
            ScalarValue::Error(SpreadsheetError::DivisionByZero),
        ),
    ];
    for (function_id, column, start_row, end_row, _) in &cases {
        commands.push(set_formula(
            address(11, *column)?,
            *function_id,
            vec![range_argument(0, *start_row, *end_row)],
        )?);
    }
    let publication =
        engine.publish(engine.prepare_command(WorkbookCommand::Batch { commands }, epoch(2)?)?)?;
    for (_, column, _, _, expected) in cases {
        assert_eq!(
            publication
                .version()
                .calculation()
                .cell_value(address(11, column)?),
            Some(&expected)
        );
    }
    Ok(())
}

#[test]
fn aggregate_family_rejects_missing_required_first_argument() -> Result<(), Box<dyn Error>> {
    let engine = engine()?;
    for (column, function_id) in [
        FormulaFunctionId::COUNT,
        FormulaFunctionId::COUNTA,
        FormulaFunctionId::MIN,
        FormulaFunctionId::MAX,
        FormulaFunctionId::AVERAGE,
    ]
    .into_iter()
    .enumerate()
    {
        let formula = aggregate_formula(function_id, Vec::new())?;
        assert_eq!(
            engine
                .prepare_command(
                    WorkbookCommand::SetCellFormula {
                        address: address(12, u32::try_from(column)?)?,
                        formula,
                    },
                    epoch(2)?,
                )
                .err(),
            Some(PrepareError::UnsupportedFormula(
                ReferenceKernelFormulaError::InvalidFunctionArity {
                    node: FormulaNodeId::new(0),
                    function_id,
                    expected: FormulaFunctionArity::Inclusive {
                        minimum: 1,
                        maximum: 255,
                    },
                    actual: 0,
                }
            ))
        );
    }
    Ok(())
}
